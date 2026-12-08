import assert from "node:assert/strict";
import test from "node:test";
import vm from "node:vm";

import { buildPowerPointInspectScript, inspectPowerPoint } from "../tools/live/office-inspect.mjs";

function runPptJxaWithMockApp(mockApp, argv = ["", "10"]) {
  const script = buildPowerPointInspectScript();
  const sandbox = {
    Application: () => mockApp,
  };
  vm.createContext(sandbox);
  vm.runInContext(script, sandbox);
  return JSON.parse(sandbox.run(argv));
}

test("inspectPowerPoint JXA script reads topPosition/leftPosition and falls back safely to top/left, sl.shapes[j], and text()", () => {
  // Shape 0: standard macOS PowerPoint JXA properties (topPosition & leftPosition; top() throws!)
  const shape0 = {
    name: () => "Title 1",
    shapeType: () => "placeholder",
    leftPosition: () => 50.4,
    left: () => { throw new Error("no left"); },
    topPosition: () => 36.2,
    top: () => { throw new Error("top() throws on macOS PowerPoint"); },
    width: () => 620,
    height: () => 90,
    zOrderPosition: () => 1,
    hasChart: () => false,
    hasTable: () => false,
    placeholderFormat: { placeholderType: () => "title" },
    hasTextFrame: () => true,
    textFrame: {
      textRange: {
        paragraphs: () => [{ content: () => "Quarterly Review\r" }],
      },
    },
  };

  // Shape 1: rawShapes[1] throws on topPosition/leftPosition/name/text, but sl.shapes[1] succeeds via top()/left()/text()
  const brokenShape1 = {
    name: () => { throw new Error("stale ref"); },
    shapeType: () => "textBox",
    leftPosition: () => { throw new Error("no leftPosition"); },
    left: () => { throw new Error("stale"); },
    topPosition: () => { throw new Error("no topPosition"); },
    top: () => { throw new Error("stale"); },
    width: () => { throw new Error("stale"); },
    height: () => { throw new Error("stale"); },
    zOrderPosition: () => { throw new Error("stale"); },
    hasChart: () => false,
    hasTable: () => false,
    hasTextFrame: () => { throw new Error("stale"); },
  };
  const fallbackShape1 = {
    name: () => "Body Box",
    shapeType: () => "textBox",
    leftPosition: () => { throw new Error("no leftPosition"); },
    left: () => 50,
    topPosition: () => { throw new Error("no topPosition"); },
    top: () => 140,
    width: () => 600,
    height: () => 220,
    zOrderPosition: () => 2,
    hasTextFrame: () => true,
    textFrame: {
      textRange: {
        paragraphs: () => { throw new Error("no paragraphs"); },
        content: () => { throw new Error("no content"); },
        text: () => "Bullet A\nBullet B",
      },
    },
  };

  const shapesFn = () => [shape0, brokenShape1];
  shapesFn[0] = shape0;
  shapesFn[1] = fallbackShape1;

  const noteShape0 = { placeholderFormat: { placeholderType: () => "slideImage" }, hasTextFrame: () => false };
  const noteShape1 = {
    placeholderFormat: { placeholderType: () => "body" },
    hasTextFrame: () => true,
    textFrame: {
      textRange: {
        content: () => { throw new Error("no content"); },
        text: () => "Speaker notes fallback",
      },
    },
  };
  const noteShapesFn = () => [noteShape0, noteShape1];
  noteShapesFn[0] = noteShape0;
  noteShapesFn[1] = noteShape1;

  const slide0 = {
    layout: () => "Title and Content",
    notesPage: { shapes: noteShapesFn },
    shapes: shapesFn,
  };

  const mockApp = {
    activePresentation: {
      name: () => "Deck.pptx",
      slides: () => [slide0],
    },
    presentations: () => [],
  };

  const out = inspectPowerPoint("", {
    runJxa: (script, argv) => {
      assert.ok(script.includes("topPosition"));
      return runPptJxaWithMockApp(mockApp, argv);
    },
  });

  assert.equal(out.presentation, "Deck.pptx");
  assert.equal(out.slideCount, 1);
  assert.equal(out.slides[0].titleText, "Quarterly Review");
  assert.equal(out.slides[0].notesText, "Speaker notes fallback");

  const [s0, s1] = out.slides[0].shapes;
  assert.equal(s0.name, "Title 1");
  assert.equal(s0.left, 50);
  assert.equal(s0.top, 36);
  assert.equal(s0.width, 620);
  assert.equal(s0.height, 90);
  assert.deepEqual(s0.paragraphs, ["Quarterly Review"]);

  assert.equal(s1.name, "Body Box");
  assert.equal(s1.left, 50);
  assert.equal(s1.top, 140);
  assert.equal(s1.width, 600);
  assert.equal(s1.height, 220);
  assert.deepEqual(s1.paragraphs, ["Bullet A", "Bullet B"]);
  assert.equal(s1.text, "Bullet A\nBullet B");
  assert.deepEqual(out.overlaps, []);
});
