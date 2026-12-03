// Letting the model *look* at the document.
//
// A styling change can be described but not verified in text: "the header is bold" is a
// claim, and the model has no way to check it. This module carries the rules for handing
// an image to the model — how big, which shape, and what to do when the model cannot see.
//
// The image never touches the network except as part of a chat request to the configured model server: it is
// produced by Office.js in the pane and passed as a data URL.

/** One image, as the pane's capture verbs return it. */
export const MAX_IMAGE_BYTES = 768 * 1024; // ~0.75 MB of base64 is already far too much
export const MAX_IMAGE_WIDTH = 1024;

export function byteLength(base64) {
  const s = String(base64 ?? "").replace(/^data:[^;]+;base64,/, "");
  const padding = s.endsWith("==") ? 2 : s.endsWith("=") ? 1 : 0;
  return Math.floor((s.length * 3) / 4) - padding;
}

export function dataUrl({ mime = "image/png", base64 }) {
  const raw = String(base64 ?? "").replace(/^data:[^;]+;base64,/, "");
  return `data:${mime};base64,${raw}`;
}

/**
 * Validate a capture. Returns the image as the wire shape, or throws with a message the
 * model can read ("too large; ask for a smaller width").
 */
export function acceptCapture({ base64, mime = "image/png", width = null, height = null, label = "document" } = {}) {
  const bytes = byteLength(base64);
  if (!base64) {
    const err = new Error(`the ${label} produced no image data`);
    err.code = "UNSUPPORTED";
    throw err;
  }
  if (bytes > MAX_IMAGE_BYTES) {
    const err = new Error(
      `the ${label} image is ${Math.round(bytes / 1024)} KB, over the ${Math.round(MAX_IMAGE_BYTES / 1024)} KB limit; capture a smaller range or a lower width`,
    );
    err.code = "TOO_LARGE";
    throw err;
  }
  return { mime, base64: String(base64).replace(/^data:[^;]+;base64,/, ""), bytes, width, height, label };
}

/**
 * The message that carries an image to the model.
 *
 * An OpenAI-compatible gateway accepts images in a *user* message, not in a tool result,
 * so the agent loop turns a capture into this shape and keeps a text summary in the tool
 * message beside it.
 */
export function imageMessage(capture, { caption = "" } = {}) {
  return {
    role: "user",
    content: [
      { type: "text", text: caption || `Here is how the ${capture.label} looks now (${capture.width ?? "?"}×${capture.height ?? "?"} px). Judge the formatting from this image rather than assuming the change worked.` },
      { type: "image_url", image_url: { url: dataUrl(capture) } },
    ],
  };
}

/** Can this model see? Unknown models answer no — silently dropping an image is worse. */
export function canSee(capability) {
  return Boolean(capability?.vision);
}

/** The refusal the model gets when it asks to look and cannot. */
export function cannotSeeMessage(modelLabel = "this model") {
  return `${modelLabel} cannot see images, so a capture would be thrown away. Judge the change from the values and formats instead, and say that you have not seen it rendered.`;
}

/** A one-line caption for a capture, used in the transcript and the tool result. */
export function describeCapture(capture) {
  return `${capture.label} · ${capture.width ?? "?"}×${capture.height ?? "?"} px · ${Math.round(capture.bytes / 1024)} KB`;
}

// ───────────────────────────────────────────────────────── message content

/**
 * The words of a message, whatever shape its content has: a string, or the parts of a
 * message that also carries images. Anything that is not text contributes nothing —
 * never "[object Object]", and never a megabyte of base64 counted as prose.
 */
export function textOf(content) {
  if (typeof content === "string") return content;
  if (!Array.isArray(content)) return "";
  return content.filter((part) => part?.type === "text").map((part) => part.text ?? "").join("\n");
}

export const imagesOf = (content) => (Array.isArray(content) ? content.filter((part) => part?.type === "image_url").map((part) => part.image_url?.url).filter(Boolean) : []);

/** Every caption this module and its callers write for a capture says this. */
const CAPTURE = /Judge the formatting/;

/**
 * A user-role message with an image is one of two things: a capture the *pane* showed the
 * model (a render of the result), or something the *user* attached. They look alike on
 * the wire; the caption tells them apart.
 */
export function isCapture(message) {
  return message?.role === "user" && Array.isArray(message.content) && CAPTURE.test(textOf(message.content));
}

/** What the user typed, for a message they wrote; null for anything else. */
export function userText(message) {
  if (message?.role !== "user" || isCapture(message)) return null;
  if (typeof message.content === "string") return message.content;
  return Array.isArray(message.content) ? textOf(message.content) : null;
}

/** The message for a prompt with images attached (data URLs). Plain text when there are none. */
export function attachmentMessage(text, images = []) {
  if (!images.length) return { role: "user", content: text };
  return { role: "user", content: [{ type: "text", text }, ...images.map((url) => ({ type: "image_url", image_url: { url } }))] };
}

export const MAX_ATTACHED_TEXT = 20_000;

/** A text file, as it is added to the message: named, fenced, and cut off with a note if long. */
export function attachedText(name, text, max = MAX_ATTACHED_TEXT) {
  const body = String(text ?? "").replace(/\r\n/g, "\n");
  const kind = /\.csv$/i.test(name) ? "csv" : /\.(md|markdown)$/i.test(name) ? "markdown" : "";
  const shown = body.length > max ? `${body.slice(0, max)}\n… (${body.length - max} more characters not included)` : body;
  // A fence longer than any run of backticks in the file, so the file cannot close it early.
  const fence = "`".repeat(Math.max(3, ...[...body.matchAll(/`+/g)].map((m) => m[0].length + 1)));
  return `[Attached file: ${name}]\n${fence}${kind}\n${shown}\n${fence}`;
}

/** The pictures the user attached in this conversation, oldest first (captures are not theirs). */
export function attachedPictures(messages = []) {
  return messages.filter((m) => m?.role === "user" && !isCapture(m)).flatMap((m) => imagesOf(m.content));
}

/**
 * A model cannot repeat a megabyte of image data, so it names a picture the user attached
 * by number ("attachment": 1) and the pane supplies the data. Returns the arguments with
 * `base64` filled in; unchanged when no attachment is named or the data was given.
 */
export function resolveAttachment(args = {}, messages = []) {
  if (args?.attachment === undefined || args?.attachment === null || args.base64) return args;
  const pictures = attachedPictures(messages);
  const n = Number(args.attachment);
  const url = Number.isInteger(n) ? pictures[n - 1] : undefined;
  if (!url) {
    const err = new Error(
      pictures.length
        ? `there is no attached picture ${args.attachment}; the user attached ${pictures.length} (numbered from 1)`
        : "the user has not attached a picture in this conversation; ask them to attach one",
    );
    err.code = "INVALID_ARGUMENT";
    throw err;
  }
  return { ...args, base64: url.replace(/^data:[^;]+;base64,/, "") };
}
