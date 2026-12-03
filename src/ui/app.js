// The pane. Three views — chat, settings, network — and one rule that outlives all of
// them: nothing goes out except to the origin in the settings, and the settings never
// leave this browser.
//
// The guard is created before anything else runs, so even a bug in this file cannot make
// an unexpected request: it would be refused by name and shown in the Network panel.

import { contractParagraphs } from "../core/contract.js";
import { createLlmClient, UNREACHABLE } from "../core/client.js";
import { createNetworkGuard } from "../core/guard.js";
import { AUTH_KINDS, DEFAULTS, clearSettings, loadSettings, originOf, saveSettings, validate } from "../core/settings.js";
import { createToolRunner, runTurn, systemPromptFor, toolsFor } from "../core/tools.js";
import { LOGO_MARK_SVG } from "./logo.js";
import { createOfficeHost } from "./office-host.js";

const AUTH_LABELS = {
  bearer: "Bearer token (Authorization: Bearer …)",
  basic: "Username and password (HTTP basic auth)",
  header: "Custom header",
  none: "No authentication",
};

const state = {
  settings: loadSettings(globalThis.localStorage),
  view: "chat",
  transcript: [],
  messages: [],
  streaming: false,
  abort: null,
  guard: null,
  client: null,
  host: createOfficeHost(null),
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

// ─────────────────────────────────────────────────────────────────────── the shell

function render() {
  const app = root();
  if (!app) return;
  app.dataset.view = state.view;
  const header = h(
    "header",
    { class: "topbar" },
    // The mark is inline SVG from src/ui/logo.js, so the header draws itself out of this file:
    // nothing is fetched, and the pane still has exactly one thing it loads from outside.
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
      h("span", {}, "Let the assistant read what I select in this document"),
    ),
    h(
      "label",
      { class: "field checkbox" },
      h("input", { type: "checkbox", id: "field-allowWrites", checked: draft.allowWrites, onchange: (event) => { draft.allowWrites = event.target.checked; refresh(); } }),
      h("span", {}, "…and let it edit this document (writes cells, tables and text without a second confirmation)"),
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

  /** Warnings and errors, and which credential fields apply to the chosen kind. */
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
    connect();
    state.view = "chat";
    render();
    // A webview that partitions or blocks local storage is a real place to be (Office on
    // the web is one): the settings are good for this session, and the pane says so
    // instead of pretending they were kept.
    if (!written.stored) {
      const status = document.getElementById("chat-status");
      if (status) status.append(h("span", { class: "warn" }, " — this browser would not store the settings: they last until the pane closes"));
    }
    return true;
  }

  async function listModels(button) {
    const written = saveSettings(globalThis.localStorage, validate(draft).settings);
    state.settings = written.settings;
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
    connect();
    render();
    const status = document.getElementById("form-status");
    if (status) status.replaceChildren(h("p", { class: "field-hint" }, had ? "Settings and credentials removed from this browser." : "There was nothing stored."));
  };

  refresh();
  return h("main", { class: "pane" }, form);
}

// ────────────────────────────────────────────────────────────────────── the chat

function chatView() {
  const configured = Boolean(state.settings.baseUrl && state.settings.model);

  const transcript = h("div", { class: "transcript", id: "transcript" });
  for (const item of state.transcript) transcript.append(item.kind === "user" ? userBubble(item.text) : assistantBubble(item.text, item.thinking, item.chips));

  if (!state.transcript.length) {
    transcript.append(
      h(
        "div",
        { class: "empty" },
        h("p", {}, configured ? "Ask about the document, or anything else." : "Point the add-in at a model server first."),
        h("p", { class: "muted" }, configured ? `Every turn goes to ${originOf(state.settings.baseUrl)} and nowhere else.` : "Settings → base URL, model, credential."),
        configured ? null : h("button", { type: "button", class: "primary", onclick: () => show("settings") }, "Open settings"),
      ),
    );
  }

  const composer = h("textarea", {
    id: "input",
    class: "composer-input",
    rows: 3,
    placeholder: configured ? "Message the model… (Enter to send, Shift+Enter for a new line)" : "Configure a model server first",
    disabled: !configured,
    onkeydown: (event) => {
      if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
        event.preventDefault();
        send();
      }
    },
  });

  const sendButton = h("button", { type: "button", class: "primary", id: "send", disabled: !configured || state.streaming, onclick: () => send() }, "Send");
  const stopButton = h("button", { type: "button", class: "secondary", id: "stop", hidden: !state.streaming, onclick: () => stop() }, "Stop");

  const footer = h(
    "div",
    { class: "composer" },
    composer,
    h(
      "div",
      { class: "composer-actions" },
      h("button", { type: "button", class: "link", id: "use-selection", title: "Paste what you have selected in the document into the message", onclick: () => useSelection() }, "Use selection"),
      h("span", { class: "spacer" }),
      stopButton,
      sendButton,
    ),
  );

  const hostBadge = state.host.kind && state.host.kind !== "none" && state.host.kind !== "generic" ? ` · ${state.host.kind}` : "";
  const status = h(
    "div",
    { class: "chat-status", id: "chat-status" },
    h("span", { class: `dot ${configured ? "ok" : "off"}` }),
    configured ? `${state.settings.model} · ${originOf(state.settings.baseUrl)}${hostBadge}` : "not configured",
  );

  state.after.push(() => document.getElementById("input")?.focus());
  return h("main", { class: "pane chat" }, status, transcript, footer);
}

function userBubble(text) {
  return h("div", { class: "msg user" }, h("div", { class: "body", text }));
}

function assistantBubble(text = "", thinking = "", chips = []) {
  const node = h("div", { class: "msg assistant" });
  const thinkingNode = h("div", { class: "thinking", text: thinking, hidden: !thinking });
  const body = h("div", { class: "body", text });
  node.append(thinkingNode, body);
  if (chips.length) node.append(h("div", { class: "chips" }, ...chips.map((chip) => h("span", { class: `chip${chip.ok === false ? " bad" : ""}` }, chip.label))));
  return node;
}

/** The bubble a stream writes into, so each event appends instead of re-rendering. */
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
  const send = document.getElementById("send");
  const stop = document.getElementById("stop");
  if (send) send.disabled = on;
  if (stop) stop.hidden = !on;
}

function stop() {
  state.abort?.abort();
}

async function useSelection() {
  const input = document.getElementById("input");
  if (!input || !state.host.available) return;
  try {
    const selection = await state.host.readSelection();
    if (!selection.text) return;
    input.value = input.value ? `${input.value}\n\n${selection.text}` : selection.text;
    input.focus();
  } catch (error) {
    const status = document.getElementById("chat-status");
    if (status) status.append(h("span", { class: "warn" }, ` — could not read the selection: ${error?.message ?? error}`));
  }
}

/**
 * One turn: the user's message, then whatever the model does with it. The transcript is
 * drawn as it arrives; the conversation the API sees is built from the same events, so
 * a tool round is in the history exactly as the server sent it.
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

  input.value = "";
  document.querySelector("#transcript .empty")?.remove();
  transcriptPush({ kind: "user", text });
  document.getElementById("transcript")?.append(userBubble(text));
  const entry = { kind: "assistant", text: "", thinking: "", chips: [] };
  transcriptPush(entry);
  const bubble = openBubble();
  setStreaming(true);
  state.abort = new AbortController();

  const streamingText = [];
  const runner = state.settings.toolsEnabled ? createToolRunner({ host: state.host }) : null;
  const entered = [...state.messages, { role: "user", content: text }];

  try {
    const result = await runTurn({
      client: state.client,
      model: state.settings.model,
      messages: entered,
      tools: toolsFor(state.settings, state.host.kind),
      systemPrompt: systemPromptFor(state.settings, state.host.kind),
      runner,
      onEvent: (event) => {
        if (event.type === "text") {
          streamingText.push(event.text);
          entry.text += event.text;
          bubble.appendText(event.text);
        } else if (event.type === "thinking") {
          entry.thinking += event.text;
          bubble.appendThinking(event.text);
        } else if (event.type === "tool_start") {
          const label = `${event.name}…`;
          entry.chips.push({ label, ok: null });
          bubble.chip(label, null);
        } else if (event.type === "tool_result") {
          const label = event.ok ? `${event.name} ok` : `${event.name} failed`;
          entry.chips.push({ label, ok: event.ok });
          bubble.chip(label, event.ok);
        }
      },
      signal: state.abort.signal,
    });
    entry.text = result.text;
    state.messages = [...result.messages, { role: "assistant", content: result.text }];
  } catch (error) {
    const aborted = error?.name === "AbortError" || state.abort?.signal.aborted;
    if (aborted) {
      entry.text += "\n(stopped)";
      bubble.appendText("\n(stopped)");
      if (streamingText.length) state.messages = [...entered, { role: "assistant", content: streamingText.join("") }];
    } else {
      const message = error?.message ?? String(error);
      const display = message === UNREACHABLE ? "Could not reach the model server." : message;
      entry.text = entry.text ? `${entry.text}\n${display}` : display;
      bubble.fail(display, hintFor(error));
      state.messages = entered;
    }
    if (error && error.code) {
      entry.chips.push({ label: error.code, ok: false });
      bubble.chip(error.code, false);
    }
  } finally {
    setStreaming(false);
    state.abort = null;
    if (!bubble.node.isConnected && state.view === "chat") render();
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

/** Office.onReady, with a fallback so the page also works in a plain browser. */
function officeReady() {
  return new Promise((resolve) => {
    const Office = globalThis.Office;
    if (!Office?.onReady) {
      resolve(false);
      return;
    }
    let settled = false;
    const finish = (value) => {
      if (settled) return;
      settled = true;
      resolve(value);
    };
    try {
      Office.onReady((info) => finish(info ?? true));
    } catch {
      finish(false);
    }
    setTimeout(() => finish(false), 5000);
  });
}

async function boot() {
  // First, before any view exists: the guard, pinned to the saved origin.
  state.guard = createNetworkGuard({ origin: currentOrigin(), window: globalThis, install: typeof window !== "undefined" });
  state.client = createLlmClient({ settings: state.settings, guard: state.guard });
  const info = await officeReady();
  state.officeReady = Boolean(info);
  // Only now: the host reads Office, and Office exists after onReady.
  state.host = createOfficeHost(globalThis.Office ?? null, { hostInfo: typeof info === "object" ? info : null });
  if (!state.settings.baseUrl || !state.settings.model) state.view = "settings";
  render();
}

boot();
