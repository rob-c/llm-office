// A small, strict DOM: enough of the browser for src/ui/app.js to draw the pane, and no
// more. It is in support/ rather than test/ because the test runner would otherwise try to
// run it as a test.
//
// The rules it keeps that a mock would not:
//
//   · appending a node moves it: a node has one parent, and append() takes it away from the
//     last one. isConnected walks up to the document, so a view that was replaced really is
//     detached — that is what the pane checks after a stream.
//   · a disabled control does not fire a click, and a hidden one is still in the tree.
//   · attributes that a browser reflects as properties (id, value, checked, disabled, hidden,
//     selected, title, name, type) are reflected here too, because that is how the pane sets
//     them: `h("input", { checked: true })` is setAttribute("checked"), and the checkbox has
//     to read back as checked.
//   · replaceChildren() with null appends a text node "null", as the spec says, so a pane
//     that passes null where it meant nothing is caught rather than forgiven.

class FakeNodeBase {
  constructor() {
    this.parentNode = null;
  }
}

class FakeText extends FakeNodeBase {
  constructor(data) {
    super();
    this.nodeType = 3;
    this.data = String(data);
  }

  get textContent() {
    return this.data;
  }

  set textContent(value) {
    this.data = String(value);
  }

  /** A text node has no children, no attributes and no listeners: nothing to see through. */
  get childNodes() {
    return [];
  }

  get isConnected() {
    return connected(this);
  }

  remove() {
    detach(this);
  }

  get parentElement() {
    return this.parentNode && this.parentNode.nodeType === 1 ? this.parentNode : null;
  }
}

/** A node is connected when the document is one of its ancestors. */
function connected(node) {
  let at = node;
  while (at) {
    if (at.nodeType === 9) return true;
    at = at.parentNode;
  }
  return false;
}

function detach(node) {
  if (!node.parentNode) return;
  const siblings = node.parentNode.childNodes;
  const at = siblings.indexOf(node);
  if (at >= 0) siblings.splice(at, 1);
  node.parentNode = null;
}

const REFLECTED = ["id", "value", "checked", "disabled", "hidden", "selected", "title", "name", "type", "placeholder", "rows", "list", "spellcheck", "autocomplete"];

class FakeElement extends FakeNodeBase {
  constructor(tagName, document) {
    super();
    this.nodeType = 1;
    this.ownerDocument = document;
    this._document = document;
    this.localName = String(tagName).toLowerCase();
    this.tagName = String(tagName).toUpperCase();
    this.childNodes = [];
    this.attributes = new Map();
    this.listeners = new Map();
    this.dataset = {};
    this.style = {};
    this._classes = new Set();
    this._html = "";
    this.value = "";
    this.checked = false;
    this.disabled = false;
    this.hidden = false;
    this.selected = false;
    this.type = "";
    this.scrollTop = 0;
    this.scrollHeight = 0;
    this.classList = {
      add: (...names) => names.forEach((name) => this._classes.add(name)),
      remove: (...names) => names.forEach((name) => this._classes.delete(name)),
      contains: (name) => this._classes.has(name),
      toggle: (name, force) => {
        if (force !== undefined) {
          if (force) {
            this._classes.add(name);
            return true;
          }
          this._classes.delete(name);
          return false;
        }
        return this._classes.has(name) ? (this._classes.delete(name), false) : (this._classes.add(name), true);
      },
      get length() {
        return this._classes.size;
      },
    };
  }

  // ── tree

  get children() {
    return this.childNodes.filter((node) => node.nodeType === 1);
  }

  get firstChild() {
    return this.childNodes[0] ?? null;
  }

  get parentElement() {
    return this.parentNode && this.parentNode.nodeType === 1 ? this.parentNode : null;
  }

  get isConnected() {
    return connected(this);
  }

  appendChild(node) {
    // Anything that is not a node becomes text, exactly as the DOM would make it: that is
    // what catches a null passed where nothing was meant.
    const child = node instanceof FakeNodeBase ? node : new FakeText(node === undefined ? "undefined" : String(node));
    child._document ??= this._document;
    child.ownerDocument ??= this.ownerDocument;
    detach(child);
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }

  append(...nodes) {
    for (const node of nodes) this.appendChild(node);
  }

  prepend(...nodes) {
    for (const node of [...nodes].reverse()) {
      const child = node instanceof FakeNodeBase ? node : new FakeText(node === undefined ? "undefined" : String(node));
      child._document ??= this._document;
      child.ownerDocument ??= this.ownerDocument;
      detach(child);
      child.parentNode = this;
      this.childNodes.unshift(child);
    }
  }

  replaceChildren(...nodes) {
    for (const child of this.childNodes) child.parentNode = null;
    this.childNodes = [];
    this.append(...nodes);
  }

  remove() {
    detach(this);
  }

  removeChild(node) {
    detach(node);
    return node;
  }

  // ── attributes

  setAttribute(name, value) {
    const text = String(value);
    this.attributes.set(name, text);
    if (name === "class") this._classes = new Set(text.split(/\s+/).filter(Boolean));
    else if (REFLECTED.includes(name)) this[name] = name === "checked" || name === "disabled" || name === "hidden" || name === "selected" ? true : text;
  }

  getAttribute(name) {
    return this.attributes.has(name) ? this.attributes.get(name) : null;
  }

  hasAttribute(name) {
    return this.attributes.has(name);
  }

  removeAttribute(name) {
    this.attributes.delete(name);
    if (name === "class") this._classes = new Set();
  }

  get className() {
    return [...this._classes].join(" ");
  }

  set className(value) {
    this._classes = new Set(String(value).split(/\s+/).filter(Boolean));
  }

  get id() {
    return this.attributes.get("id") ?? "";
  }

  set id(value) {
    this.attributes.set("id", String(value));
  }

  // ── content

  get textContent() {
    return this.childNodes.map((node) => node.textContent).join("");
  }

  set textContent(value) {
    this.replaceChildren();
    const text = String(value);
    if (text) this.appendChild(new FakeText(text));
  }

  get innerHTML() {
    return this._html || this.childNodes.map((node) => (node.nodeType === 3 ? node.data : node.outerHTML ?? "")).join("");
  }

  set innerHTML(value) {
    // The pane renders Markdown through innerHTML, so this is a real (small) HTML parser
    // rather than a place to keep a string: text content, elements and attributes all have to
    // be there afterwards, or a test could not read what a person reads.
    this._html = String(value);
    this.replaceChildren();
    parseInto(this, this._html, this._document);
  }

  // ── events

  addEventListener(type, listener) {
    const list = this.listeners.get(type) ?? [];
    list.push(listener);
    this.listeners.set(type, list);
  }

  removeEventListener(type, listener) {
    const list = this.listeners.get(type) ?? [];
    this.listeners.set(
      type,
      list.filter((entry) => entry !== listener),
    );
  }

  dispatchEvent(event) {
    const ev = { defaultPrevented: false, preventDefault() { ev.defaultPrevented = true; }, ...event };
    ev.currentTarget = this;
    ev.target ??= this;
    for (const listener of this.listeners.get(ev.type) ?? []) listener(ev);
    return !ev.defaultPrevented;
  }

  /** A real browser does not deliver a click to a disabled control, and neither does this. */
  click() {
    if (this.disabled) return false;
    return this.dispatchEvent({ type: "click" });
  }

  focus() {
    if (this.ownerDocument.onFocus) this.ownerDocument.onFocus(this);
    this.ownerDocument.activeElement = this;
  }

  /** A text field's select(): everything, with the caret at the end. The pane copies a config by
   *  selecting a textarea and asking the document to copy it, so the fake needs the same call. */
  select() {
    this.selectionStart = 0;
    this.selectionEnd = String(this.value ?? "").length;
  }

  setSelectionRange(start, end) {
    this.selectionStart = start;
    this.selectionEnd = end;
  }

  blur() {
    if (this.ownerDocument.activeElement === this) this.ownerDocument.activeElement = this.ownerDocument.body ?? null;
  }

  /** A canvas, for the one place the pane draws instead of building markup (the chart). */
  getContext(kind) {
    if (this.localName !== "canvas" || kind !== "2d") return null;
    this._context ??= canvasContext(this);
    return this._context;
  }

  toDataURL(type = "image/png") {
    this._drawn ??= 0;
    return `data:${type};base64,${Buffer.from(`drawn:${this._drawn}`).toString("base64")}`;
  }

  // ── a very small selector engine: #id, .class, tag, and descendant combinators

  /** Does this element contain that one? A drag-leave asks, so a drag between children is not
   *  reported as leaving the parent. */
  contains(node) {
    if (!node) return false;
    for (let at = node; at; at = at.parentElement ?? at.parentNode) if (at === this) return true;
    return false;
  }

  matches(selector) {
    return String(selector)
      .split(",")
      .map((part) => part.trim())
      .some((part) => {
        const steps = part.split(/\s+/).filter(Boolean);
        const last = steps[steps.length - 1];
        if (!matchesSimple(this, last)) return false;
        let at = this.parentNode;
        for (let step = steps.length - 2; step >= 0; step -= 1) {
          while (at && at.nodeType === 1 && !matchesSimple(at, steps[step])) at = at.parentNode;
          if (!at || at.nodeType !== 1) return false;
          at = at.parentNode;
        }
        return true;
      });
  }

  querySelector(selector) {
    return this.querySelectorAll(selector)[0] ?? null;
  }

  querySelectorAll(selector) {
    const found = [];
    const walk = (node) => {
      for (const child of node.childNodes) {
        if (child.nodeType !== 1) continue;
        if (child.matches(selector)) found.push(child);
        walk(child);
      }
    };
    walk(this);
    return found;
  }
}

const ENTITIES = { amp: "&", lt: "<", gt: ">", quot: '"', "#39": "'", apos: "'", nbsp: " ", hellip: "…", mdash: "—", ndash: "–", middot: "·" };

/** The text with its entities resolved, as a browser would show it. */
function decodeEntities(text) {
  return String(text).replace(/&(#?[a-zA-Z0-9]+);/g, (whole, name) => ENTITIES[name] ?? whole);
}

/** Parse HTML into fake nodes under `parent`. Enough for what the pane renders, and no more. */
function parseInto(parent, html, document) {
  const source = String(html ?? "");
  const stack = [parent];
  let at = 0;
  while (at < source.length) {
    const open = source.indexOf("<", at);
    const text = open === -1 ? source.slice(at) : source.slice(at, open);
    if (text) stack[stack.length - 1].appendChild(document.createTextNode(decodeEntities(text)));
    if (open === -1) break;
    const close = source.indexOf(">", open);
    if (close === -1) {
      stack[stack.length - 1].appendChild(document.createTextNode(decodeEntities(source.slice(open))));
      break;
    }
    const tag = source.slice(open + 1, close).trim();
    at = close + 1;
    if (tag.startsWith("!--") || tag.startsWith("!")) continue;
    if (tag.startsWith("/")) {
      if (stack.length > 1) stack.pop();
      continue;
    }
    const selfClosing = tag.endsWith("/");
    const name = tag.split(/\s+/)[0].replace(/\/$/, "");
    const element = document.createElement(name);
    for (const match of tag.matchAll(/([a-zA-Z_:][-\w:.]*)(?:\s*=\s*("([^"]*)"|'([^']*)'|([^\s"'>]+)))?/g)) {
      const [, attribute, , quoted, single, bare] = match;
      if (attribute === name || attribute === "/") continue;
      element.setAttribute(attribute, decodeEntities(quoted ?? single ?? bare ?? ""));
    }
    stack[stack.length - 1].appendChild(element);
    if (!selfClosing && !["br", "img", "input", "hr", "meta", "link"].includes(name.toLowerCase())) stack.push(element);
  }
}

/**
 * A 2D canvas context that records what was drawn and answers what the drawing code asks:
 * `measureText` gives a width in proportion to the string, and a gradient is an object with
 * `addColorStop`. Every other call is recorded and ignored, which is all a test needs.
 */
function canvasContext(canvas) {
  const drawn = [];
  canvas._drawn = 0;
  const record = (name) => (...args) => {
    drawn.push({ name, args });
    canvas._drawn += 1;
    return undefined;
  };
  const context = {
    drawn,
    canvas,
    fillStyle: "#000000",
    strokeStyle: "#000000",
    font: "",
    textAlign: "start",
    textBaseline: "alphabetic",
    lineWidth: 1,
    globalAlpha: 1,
    measureText: (text) => ({ width: String(text).length * 6 }),
    createLinearGradient: () => ({ addColorStop: () => undefined }),
    createRadialGradient: () => ({ addColorStop: () => undefined }),
    setLineDash: (dash) => {
      context._dash = dash;
    },
    getImageData: () => ({ data: new Uint8ClampedArray(4) }),
  };
  for (const name of [
    "save", "restore", "scale", "translate", "rotate", "beginPath", "closePath", "moveTo", "lineTo",
    "arc", "arcTo", "rect", "roundRect", "bezierCurveTo", "quadraticCurveTo", "fill", "stroke", "clip",
    "fillRect", "strokeRect", "clearRect", "fillText", "strokeText", "drawImage", "setTransform", "resetTransform",
  ]) {
    context[name] = record(name);
  }
  return context;
}

function matchesSimple(node, step) {
  if (!step) return false;
  // One compound selector: `tag`, `.class`, `#id` and `[attr]` / `[attr="value"]`, in any order:
  // `button.cite[data-anchor]` is what the pane asks for when it wires up a citation.
  const compound = /^([a-zA-Z][-\w]*)?((?:[.#][-\w]+|\[[^\]]+\])*)$/.exec(step);
  if (!compound) return false;
  const [, tag, rest] = compound;
  if (tag && tag !== "*" && node.localName !== tag.toLowerCase()) return false;
  for (const part of rest.matchAll(/([.#])([-\w]+)|\[([^\]=]+)(?:=(?:"([^"]*)"|'([^']*)'|([^\]]*)))?\]/g)) {
    if (part[1] === "#" && node.id !== part[2]) return false;
    if (part[1] === "." && !node.classList.contains(part[2])) return false;
    if (part[3]) {
      // An attribute selector compares the attribute as it was set, which is what the renderer wrote.
      const wanted = part[4] ?? part[5] ?? part[6];
      const present = node.getAttribute?.(part[3].trim()) ?? node[part[3].trim()];
      if (present === undefined || present === null) return false;
      if (wanted !== undefined && String(present) !== wanted) return false;
    }
  }
  return true;
}

/**
 * A document, and the globals a browser would have given the pane.
 *
 * @param {object} [o]
 * @param {object} [o.storage] a Storage (getItem/setItem/removeItem) for localStorage
 * @param {object} [o.Office]  the Office global, exactly as Office.js would install it
 */
export function installBrowser({ storage = new MemoryStorage(), Office = undefined, location = undefined, title = "llm-office" } = {}) {
  const document = {
    nodeType: 9,
    activeElement: null,
    onFocus: null,
    createElement(tag) {
      return new FakeElement(tag, document);
    },
    createTextNode(text) {
      const node = new FakeText(text);
      node.ownerDocument = document;
      node._document = document;
      return node;
    },
    getElementById(id) {
      return document.querySelector(`#${id}`);
    },
    querySelector(selector) {
      return document.querySelectorAll(selector)[0] ?? null;
    },
    querySelectorAll(selector) {
      const found = [];
      const walk = (node) => {
        for (const child of node.childNodes) {
          if (child.nodeType !== 1) continue;
          if (child.matches(selector)) found.push(child);
          walk(child);
        }
      };
      walk(document);
      return found;
    },
    title,
  };
  document.childNodes = [];
  document.body = new FakeElement("body", document);
  document.documentElement = new FakeElement("html", document);
  document.documentElement.appendChild(document.body);
  document.body.parentNode = document.documentElement;
  document.documentElement.parentNode = document;
  document.childNodes.push(document.documentElement);

  globalThis.document = document;
  globalThis.Node = FakeNodeBase;
  globalThis.localStorage = storage;
  if (Office !== undefined) globalThis.Office = Office;
  if (location !== undefined) globalThis.location = location;
  // A page has a window, and `typeof window !== "undefined"` is how the pane knows it is in
  // one. Node's global is that window: the guard patches the global fetch, as it would there.
  globalThis.window = globalThis;
  // A window is an EventTarget, and the pane listens on it for `focus`. Node's global is not one,
  // so without this the listener is never attached and the branch behind it is unreachable.
  installEventTarget(globalThis);
  installEventTarget(document);
  return { document, storage };
}

/**
 * Make anything that is not one behave like an EventTarget: `addEventListener`, `removeEventListener`
 * and `dispatchEvent`, with a `fire(type, event)` the tests can call by hand.
 */
export function installEventTarget(target) {
  const listeners = new Map();
  target.addEventListener = (type, handler) => {
    if (typeof handler !== "function") return;
    if (!listeners.has(type)) listeners.set(type, []);
    listeners.get(type).push(handler);
  };
  target.removeEventListener = (type, handler) => {
    const list = listeners.get(type) ?? [];
    const at = list.indexOf(handler);
    if (at >= 0) list.splice(at, 1);
  };
  target.dispatchEvent = (event) => {
    for (const handler of [...(listeners.get(event?.type) ?? [])]) handler(event);
    return true;
  };
  /** Fire an event of `type` at this target, the way a browser would. */
  target.fire = (type, event = {}) => target.dispatchEvent({ type, target, ...event });
  target.listenerCount = (type) => (listeners.get(type) ?? []).length;
  return target;
}

/** The app's mount point, as src/ui/taskpane.html has it. */
export function mountPoint(document) {
  const app = document.createElement("div");
  app.id = "app";
  document.body.appendChild(app);
  return app;
}

// ── what a person does to a form

export const el = (document, id) => document.getElementById(id);
export const textOf = (node) => (node ? node.textContent : "");

/** Type into a field: set its value and fire `input`, as every keystroke does. */
export function typeInto(node, text) {
  node.value = String(text);
  node.dispatchEvent({ type: "input", target: node });
  return node;
}

/** Tick or untick a checkbox, and fire `change`. */
export function setChecked(node, checked) {
  node.checked = Boolean(checked);
  node.dispatchEvent({ type: "change", target: node });
  return node;
}

/** Pick an option in a select, and fire `change`. */
export function choose(node, value) {
  node.value = String(value);
  node.dispatchEvent({ type: "change", target: node });
  return node;
}

/** Press a key in a field, and fire `keydown`. */
export function pressKey(node, key, { shiftKey = false, isComposing = false } = {}) {
  return node.dispatchEvent({ type: "keydown", key, shiftKey, isComposing, target: node, preventDefault() {} });
}

/** Submit a form the way a submit button does. */
export function submit(form) {
  return form.dispatchEvent({ type: "submit" });
}

/** Everything drawn inside the mount point, as plain text: the pane's words, in order. */
export function drawnText(document) {
  const app = document.getElementById("app");
  return app ? app.textContent : "";
}

/** A Storage, as a browser has one: a Map behind getItem/setItem/removeItem. */
export class MemoryStorage {
  #map = new Map();
  /** Set this to make the browser refuse to store anything: Office on the web can. */
  blocked = false;

  getItem(key) {
    return this.#map.has(key) ? this.#map.get(key) : null;
  }

  setItem(key, value) {
    if (this.blocked) throw new Error("SecurityError: storage is blocked or partitioned");
    this.#map.set(key, String(value));
  }

  removeItem(key) {
    this.#map.delete(key);
  }

  get size() {
    return this.#map.size;
  }

  keys() {
    return [...this.#map.keys()];
  }
}
