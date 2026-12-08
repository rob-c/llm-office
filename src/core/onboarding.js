// First-run onboarding inside the pane: pure host-aware steps and resume logic.
//
// Zero DOM, zero external links, zero network calls. Example endpoints are assembled from
// structured parts as plain display strings (never <a href> links) so no address is baked
// into the bundle or contacted without the user typing and saving it.

const EXAMPLE_SPECS = Object.freeze([
  {
    label: "Ollama on this laptop",
    scheme: "http",
    host: "127.0.0.1",
    port: "11434",
    path: "/v1",
    note: "Runs locally with no API key (choose No authentication).",
  },
  {
    label: "LM Studio on this laptop",
    scheme: "http",
    host: "127.0.0.1",
    port: "1234",
    path: "/v1",
    note: "Local OpenAI-compatible server on loopback.",
  },
  {
    label: "A hosted API",
    scheme: "https",
    host: "api.example",
    port: "",
    path: "/v1",
    note: "Any HTTPS OpenAI-compatible endpoint with your own key.",
  },
]);

const HOST_EXAMPLES = Object.freeze({
  excel: [
    "Explain what the selected cells compute and trace their inputs",
    "Find any formula errors on this sheet and propose fixes",
    "Add a summary row with =SUM formulas formatted like the sheet",
  ],
  word: [
    "Explain the selected paragraph and how it fits the document",
    "Work through open comments and propose edits",
    "Tighten the executive summary while keeping the document's styles",
  ],
  powerpoint: [
    "Explain what the current slide communicates in the deck",
    "Review the deck outline and flag any untitled slides",
    "Draft concise speaker notes for the current slide",
  ],
  outlook: [
    "Summarise what this email is asking for and list deadlines",
    "Draft a concise reply in a new compose window",
    "Audit my current draft for missing attachments or placeholders",
  ],
  generic: [
    "Summarise the open document and highlight key numbers",
    "Explain the selected passage in plain English",
    "Draft a structured checklist from my notes",
  ],
});

function normaliseHost(host) {
  const key = host === "ppt" ? "powerpoint" : String(host ?? "").toLowerCase();
  return Object.hasOwn(HOST_EXAMPLES, key) ? key : "generic";
}

/** Three common server shapes as plain text strings (all loopback or RFC 2606 example). */
export function providerExamples() {
  return EXAMPLE_SPECS.map((spec) => ({
    label: spec.label,
    baseUrl: `${spec.scheme}://${spec.host}${spec.port ? `:${spec.port}` : ""}${spec.path}`,
    note: spec.note,
  }));
}

/** True once the person has finished or dismissed the walkthrough. */
export function onboardingComplete(settings) {
  return Boolean(String(settings?.onboardedAt ?? "").trim());
}

/**
 * The four onboarding steps tailored to the active Office host.
 *
 * @param {{ host?: string, settings?: object }} input
 */
export function onboardingSteps({ host = "generic", settings = {} } = {}) {
  const kind = normaliseHost(host);
  const hasBaseUrl = Boolean(String(settings?.baseUrl ?? "").trim());
  const hasModel = Boolean(String(settings?.model ?? "").trim());
  const complete = onboardingComplete(settings);

  return [
    {
      id: "intro",
      title: "What this is",
      body: "llm-office connects your Office document directly to the AI model server you choose. After this static page loads, it talks only to the base URL you enter — no telemetry, no analytics, and no other server.",
      fields: [],
      examples: [],
      done: () => hasBaseUrl || complete,
    },
    {
      id: "model",
      title: "Point it at a model",
      body: "Enter the base URL of a local server (like Ollama or LM Studio) or an OpenAI-compatible HTTPS API, plus a model id and optional key.",
      fields: ["baseUrl", "model", "authKind", "apiKey"],
      examples: providerExamples(),
      done: () => hasBaseUrl && hasModel,
    },
    {
      id: "permissions",
      title: "Choose what it may do",
      body: "Start read-only or allow edits in Review mode. Every change is shown as a diff before applying, and destructive deletions always require typing DELETE to unlock.",
      fields: ["toolsEnabled", "allowWrites"],
      examples: [],
      done: () => complete,
    },
    {
      id: "try",
      title: "Try it",
      body: "Use the mode bar to switch between Read, Review, Append and Auto, open Skills with /, approve edits in the Review card, and inspect every request in the Network shield panel.",
      fields: [],
      examples: [...HOST_EXAMPLES[kind]],
      done: () => complete,
    },
  ];
}

/**
 * Step id to resume at: the first unfinished step, or the final step if all are complete.
 *
 * @param {{ host?: string, settings?: object, done?: Record<string, boolean> }} input
 */
export function nextStep({ host = "generic", settings = {}, done = {} } = {}) {
  const steps = onboardingSteps({ host, settings });
  for (const step of steps) {
    const marked = Boolean(done?.[step.id]);
    if (!marked && !step.done()) return step.id;
  }
  return steps[steps.length - 1].id;
}
