// One-click "explain this selection": pure prompt & chip builders for every Office host.
//
// Builds a local prompt that names the selection's anchor in the host's own citation form
// ([Sheet!B2:B9], [¶14], [slide 3]) without embedding untrusted selection text as
// instructions (the pane passes the selection body inside <document_content> separately).

function hostKey(host) {
  return host === "ppt" ? "powerpoint" : String(host ?? "").toLowerCase();
}

function excelTarget(selection) {
  const address = String(selection.address ?? "").trim();
  if (!address) return null;
  const sheet = String(selection.sheet ?? "").trim();
  const anchor = sheet && !address.includes("!") ? `${sheet}!${address}` : address;
  return { anchor, sheet, address };
}

function wordTarget(selection) {
  const text = String(selection.text ?? "").trim();
  if (!text) return null;
  const rawIdx = selection.paragraph ?? selection.paragraphIndex;
  const paragraph = Number.isInteger(rawIdx) && rawIdx >= 0 ? rawIdx : null;
  const anchor = paragraph !== null ? `¶${paragraph}` : "selection";
  return { anchor, paragraph, text };
}

function pptTarget(selection) {
  const slideIdx = Number.isInteger(selection.slide)
    ? selection.slide
    : Array.isArray(selection.slides) && Number.isInteger(selection.slides[0])
      ? selection.slides[0]
      : null;
  if (slideIdx === null || slideIdx < 0) return null;
  const slideNumber = slideIdx + 1;
  const anchor = `slide ${slideNumber}`;
  const shapeCount = Array.isArray(selection.shapes) ? selection.shapes.length : 0;
  return { anchor, slideNumber, shapeCount };
}

function outlookTarget(selection) {
  const subject = String(selection.subject ?? "").trim();
  const text = String(selection.text ?? selection.body ?? "").trim();
  if (!subject && !text) return null;
  const anchor = subject || "this message";
  return { anchor, subject, text };
}

/**
 * Build the one-click Explain prompt and anchors for the active selection.
 * Returns null when there is no usable selection.
 *
 * @param {{ host?: string, selection?: object | null }} input
 * @returns {{ prompt: string, anchors: string[], title: string } | null}
 */
export function explainRequest({ host, selection } = {}) {
  if (!selection || typeof selection !== "object") return null;
  const kind = hostKey(host);

  if (kind === "excel") {
    const target = excelTarget(selection);
    if (!target) return null;
    return {
      title: `Explain ${target.anchor}`,
      anchors: [target.anchor],
      prompt: `Explain [${target.anchor}]: what does this selection compute, where do its inputs come from, and are there any edge cases or errors? Cite every range and cell you read.`,
    };
  }

  if (kind === "word") {
    const target = wordTarget(selection);
    if (!target) return null;
    const ref = target.paragraph !== null ? `[${target.anchor}]` : "the selected passage";
    const cite = target.paragraph !== null ? `[${target.anchor}]` : "[¶0]";
    return {
      title: `Explain ${target.anchor}`,
      anchors: [target.anchor],
      prompt: `Explain ${ref}: what is this passage saying, what commitments or definitions does it introduce, and how does it relate to the rest of the document? Cite exact paragraphs like ${cite}.`,
    };
  }

  if (kind === "powerpoint") {
    const target = pptTarget(selection);
    if (!target) return null;
    const focus = target.shapeCount ? ` (focusing on the ${target.shapeCount} selected shape${target.shapeCount === 1 ? "" : "s"})` : "";
    return {
      title: `Explain ${target.anchor}`,
      anchors: [target.anchor],
      prompt: `Explain [${target.anchor}]${focus}: what is this slide trying to communicate, and how does it connect to the rest of the deck? Cite [${target.anchor}] and any related slides.`,
    };
  }

  if (kind === "outlook") {
    const target = outlookTarget(selection);
    if (!target) return null;
    const ref = target.subject ? `the email “${target.subject}”` : "this email";
    return {
      title: `Explain ${target.anchor}`,
      anchors: [target.anchor],
      prompt: `Explain ${ref}: what is the sender asking for, what dates or commitments does it contain, and what open questions remain?`,
    };
  }

  return null;
}

/**
 * Narrower follow-up explain chips supported by the current selection (at most 3).
 *
 * @param {{ host?: string, selection?: object | null, facts?: object }} input
 * @returns {Array<{ id: string, label: string, prompt: string }>}
 */
export function explainChips({ host, selection, facts = {} } = {}) {
  const base = explainRequest({ host, selection });
  if (!base) return [];
  const kind = hostKey(host);
  const anchor = base.anchors[0];

  if (kind === "excel") {
    const rawFormula = selection.formula ?? facts?.selection?.formula;
    const hasFormula = typeof rawFormula === "string" && rawFormula.trim().startsWith("=");
    if (hasFormula) {
      return [
        {
          id: "trace-formula",
          label: "Trace the formula",
          prompt: `Trace the formula in [${anchor}] step by step and cite every input cell it reads.`,
        },
        {
          id: "precedents",
          label: "Which cells does it read",
          prompt: `List every cell and sheet that [${anchor}] reads, with its current value and role.`,
        },
        {
          id: "sensitivity",
          label: "What if 10% lower?",
          prompt: `Estimate what changes if the main input driving [${anchor}] is 10% lower, citing [${anchor}] and its inputs.`,
        },
      ];
    }
    return [
      {
        id: "explain-range",
        label: "Explain this range",
        prompt: base.prompt,
      },
      {
        id: "check-inputs",
        label: "Which cells feed it",
        prompt: `Read [${anchor}] and tell me which inputs or formulas drive these values. Cite every range.`,
      },
      {
        id: "sensitivity",
        label: "What if 10% lower?",
        prompt: `What changes downstream if the values in [${anchor}] are 10% lower? Cite affected cells.`,
      },
    ];
  }

  if (kind === "word") {
    const hasPara = anchor.startsWith("¶");
    const ref = hasPara ? `[${anchor}]` : "the selected passage";
    const citeTail = hasPara ? ` Cite [${anchor}].` : " Cite exact paragraphs like [¶0].";
    return [
      {
        id: "explain-passage",
        label: "Explain passage",
        prompt: base.prompt,
      },
      {
        id: "doc-context",
        label: "How it fits the document",
        prompt: `Compare ${ref} against the rest of the document: does anything contradict or depend on it? Cite paragraphs.`,
      },
      {
        id: "plain-english",
        label: "Plain-English summary",
        prompt: `Summarise ${ref} in plain English and flag any ambiguous wording.${citeTail}`,
      },
    ];
  }

  if (kind === "powerpoint") {
    return [
      {
        id: "explain-slide",
        label: "Explain this slide",
        prompt: base.prompt,
      },
      {
        id: "deck-role",
        label: "Role in the deck",
        prompt: `How does [${anchor}] fit into the deck's storyline, and does it repeat or contradict another slide? Cite slide numbers.`,
      },
      {
        id: "clarity-check",
        label: "Check clarity",
        prompt: `Review [${anchor}] for clarity and takeaway: what is the main message and what could be sharper?`,
      },
    ];
  }

  return [
    {
      id: "asks",
      label: "What it asks for",
      prompt: `List every action item and request in this email, with owners and deadlines if stated.`,
    },
    {
      id: "commitments",
      label: "Commitments & dates",
      prompt: `What commitments, dates, or deliverables are stated or implied in this email?`,
    },
    {
      id: "open-questions",
      label: "Open questions",
      prompt: `Identify any missing details, ambiguities, or risks in this email before replying.`,
    },
  ];
}
