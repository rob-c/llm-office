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

/** Read width & height from a PNG IHDR chunk (bytes 16..23), or null if not a valid PNG. */
export function pngDimensions(base64) {
  const raw = String(base64 ?? "").replace(/^data:[^;]+;base64,/, "");
  if (raw.length < 32) return null;
  try {
    const bin = atob(raw.slice(0, 36));
    if (bin.length < 24) return null;
    if (bin.charCodeAt(0) !== 0x89 || bin.charCodeAt(1) !== 0x50 || bin.charCodeAt(2) !== 0x4e || bin.charCodeAt(3) !== 0x47) return null;
    const u32 = (off) => ((bin.charCodeAt(off) << 24) | (bin.charCodeAt(off + 1) << 16) | (bin.charCodeAt(off + 2) << 8) | bin.charCodeAt(off + 3)) >>> 0;
    const width = u32(16);
    const height = u32(20);
    return width > 0 && height > 0 ? { width, height } : null;
  } catch {
    return null;
  }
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
  const clean = String(base64).replace(/^data:[^;]+;base64,/, "");
  const dims = width == null || height == null ? pngDimensions(clean) : null;
  const w = width ?? dims?.width ?? null;
  const h = height ?? dims?.height ?? null;
  if ((w && w > MAX_IMAGE_WIDTH) || (h && h > MAX_IMAGE_WIDTH)) {
    const err = new Error(
      `the ${label} image is ${w ?? "?"}×${h ?? "?"} px, over the ${MAX_IMAGE_WIDTH} px limit; capture a smaller range or a lower width`,
    );
    err.code = "TOO_LARGE";
    throw err;
  }
  return { mime, base64: clean, bytes, width: w, height: h, label };
}

/**
 * Downscale a data-URL image locally using an in-memory HTMLCanvasElement (zero external
 * libraries, data: URLs only so strict CSP `img-src data:` is never violated).
 */
export async function canvasResize({ base64, mime = "image/png", maxWidth = MAX_IMAGE_WIDTH, maxBytes = MAX_IMAGE_BYTES } = {}) {
  if (typeof document === "undefined" || typeof Image === "undefined") return null;
  const img = new Image();
  const loaded = await new Promise((resolve) => {
    img.onload = () => resolve(true);
    img.onerror = () => resolve(false);
    img.src = dataUrl({ mime, base64 });
  });
  if (!loaded || !(img.width > 0 && img.height > 0)) return null;
  let scale = Math.min(1, maxWidth / Math.max(img.width, img.height));
  const render = (s, outMime, quality) => {
    const w = Math.max(1, Math.round(img.width * s));
    const h = Math.max(1, Math.round(img.height * s));
    const canvas = document.createElement("canvas");
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext("2d");
    ctx.drawImage(img, 0, 0, w, h);
    const out = quality === undefined ? canvas.toDataURL(outMime) : canvas.toDataURL(outMime, quality);
    const clean = String(out).replace(/^data:[^;]+;base64,/, "");
    return { base64: clean, mime: outMime, width: w, height: h, bytes: byteLength(clean) };
  };
  const png = render(scale, "image/png");
  if (png.bytes <= maxBytes) return png;
  for (const [s, q] of [[scale, 0.85], [scale, 0.7], [scale * 0.7, 0.65], [scale * 0.5, 0.55]]) {
    const jpg = render(s, "image/jpeg", q);
    if (jpg.bytes <= maxBytes) return jpg;
  }
  return render(scale * 0.5, "image/jpeg", 0.5);
}

/**
 * Ensure an image (document capture or user attachment) fits within MAX_IMAGE_WIDTH and
 * MAX_IMAGE_BYTES, downscaling locally via canvas when oversized, then validating via acceptCapture.
 */
export async function fitImage({
  base64,
  mime = "image/png",
  width = null,
  height = null,
  maxWidth = MAX_IMAGE_WIDTH,
  maxBytes = MAX_IMAGE_BYTES,
  label = "image",
  resize = canvasResize,
} = {}) {
  const clean = String(base64 ?? "").replace(/^data:[^;]+;base64,/, "");
  if (!clean) return acceptCapture({ base64: "", mime, label });
  const capW = Math.min(Math.max(1, Number(maxWidth) || MAX_IMAGE_WIDTH), MAX_IMAGE_WIDTH);
  const bytes = byteLength(clean);
  const dims = width != null && height != null ? { width, height } : pngDimensions(clean);
  const tooWide = Boolean(dims && (dims.width > capW || dims.height > capW));
  const needsResize = bytes > maxBytes || tooWide || (dims === null && mime !== "image/png");
  if (needsResize && typeof resize === "function") {
    const resized = await resize({ base64: clean, mime, maxWidth: capW, maxBytes });
    if (resized?.base64) {
      return { ...acceptCapture({ ...resized, label }), resized: true };
    }
  }
  return { ...acceptCapture({ base64: clean, mime, width, height, label }), resized: false };
}

/** Resolve effective vision capability from Settings (`auto` | `on` | `off`) and server model info. */
export function resolveVision({ visionMode = "auto", modelInfo = null } = {}) {
  if (visionMode === "on") return true;
  if (visionMode === "off") return false;
  return canSee(modelInfo);
}

/**
 * The message that carries an image to the model.
 *
 * An OpenAI-compatible gateway accepts images in a *user* message, not in a tool result,
 * so the agent loop turns a capture into this shape and keeps a text summary in the tool
 * message beside it.
 */
/** Structural registry of capture content arrays — never serialized on the wire and never confused with user prose. */
const CAPTURE_CONTENTS = new WeakSet();

export function imageMessage(capture, { caption = "" } = {}) {
  const content = [
    { type: "text", text: caption || `Here is how the ${capture.label} looks now (${capture.width ?? "?"}×${capture.height ?? "?"} px). Judge the formatting from this image rather than assuming the change worked.` },
    { type: "image_url", image_url: { url: dataUrl(capture) } },
  ];
  CAPTURE_CONTENTS.add(content);
  return { role: "user", content };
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

/**
 * A user-role message with an image is one of two things: a capture the *pane* showed the
 * model (a render of the result), or something the *user* attached. They look alike on
 * the wire; CAPTURE_CONTENTS tells them apart structurally so user prose is never misclassified.
 */
export function isCapture(message) {
  return message?.role === "user" && Array.isArray(message.content) && CAPTURE_CONTENTS.has(message.content);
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
