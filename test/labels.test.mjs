import assert from "node:assert/strict";
import test from "node:test";
import {
  DEFAULT_ORDER,
  isUnknownLabel,
  labelFromOffice,
  labelPolicy,
  labelRank,
  normaliseLabel,
} from "../src/core/labels.js";

test("normaliseLabel accepts strings and Office label objects, returning null when empty", () => {
  assert.equal(normaliseLabel(null), null);
  assert.equal(normaliseLabel(""), null);
  assert.equal(normaliseLabel("   "), null);
  assert.equal(normaliseLabel(42), null);
  assert.equal(normaliseLabel({}), null);

  assert.deepEqual(normaliseLabel("Confidential"), { id: "", name: "Confidential", sensitivity: null, tooltip: "" });
  assert.deepEqual(
    normaliseLabel({ id: "lbl-1", name: "Highly Confidential", sensitivity: 4, tooltip: "Board only" }),
    { id: "lbl-1", name: "Highly Confidential", sensitivity: 4, tooltip: "Board only" },
  );
  assert.deepEqual(
    normaliseLabel({ sensitivityLabelId: "lbl-2", displayName: "Internal", description: "Staff", sensitivity: "NaN" }),
    { id: "lbl-2", name: "Internal", sensitivity: null, tooltip: "Staff" },
  );
  assert.equal(normaliseLabel({ label: "Public" }).name, "Public");
});

test("labelRank orders all five default labels, matches prefixes, and ranks unknown labels as confidential", () => {
  assert.equal(labelRank(null), 0);
  assert.equal(labelRank(""), 0);
  assert.equal(labelRank("Public"), 0);
  assert.equal(labelRank("General"), 1);
  assert.equal(labelRank("Internal — All Staff"), 2);
  assert.equal(labelRank("Confidential / Finance"), 3);
  assert.equal(labelRank("Highly Confidential — Restricted"), 4);
  assert.equal(labelRank({ name: "Secret Project X" }), 3);
  assert.equal(labelRank("Custom", ["low", "high"]), 0);
  assert.equal(DEFAULT_ORDER.length, 5);

  assert.equal(isUnknownLabel(""), false);
  assert.equal(isUnknownLabel("Public"), false);
  assert.equal(isUnknownLabel("Board Eyes Only"), true);
});

test("labelPolicy restricts above threshold, permits below, and handles unavailable hosts", () => {
  const unavailOff = labelPolicy({ status: "unavailable", unknownIsRestricted: false });
  assert.equal(unavailOff.restricted, false);
  assert.ok(unavailOff.allowedModes.includes("yolo"));
  assert.match(unavailOff.note, /unavailable in this host/);
  assert.equal(unavailOff.banner, null);

  const unavailOn = labelPolicy({ status: "unavailable", unknownIsRestricted: true, allowWrites: true });
  assert.equal(unavailOn.restricted, true);
  assert.deepEqual(unavailOn.allowedModes, ["read-only", "review"]);
  assert.match(unavailOn.note, /Review mode and typing DELETE/);
  assert.equal(unavailOn.banner.tone, "warn");

  const unavailOnReadOnly = labelPolicy({ status: "unavailable", unknownIsRestricted: true, allowWrites: false });
  assert.equal(unavailOnReadOnly.banner, null);

  const none = labelPolicy({ status: "available", label: null });
  assert.equal(none.restricted, false);
  assert.match(none.note, /no sensitivity label/);

  const low = labelPolicy({ status: "available", label: { name: "Internal" }, threshold: "confidential" });
  assert.equal(low.restricted, false);
  assert.match(low.note, /below the/);
  assert.equal(labelPolicy({ status: "available", label: { name: "Public" }, threshold: "" }).restricted, false);
  assert.equal(isUnknownLabel(null), false);

  const highYolo = labelPolicy({
    status: "available",
    label: { name: "Highly Confidential" },
    mode: "yolo",
    threshold: "confidential",
  });
  assert.equal(highYolo.restricted, true);
  assert.deepEqual(highYolo.allowedModes, ["read-only", "review"]);
  assert.match(highYolo.note, /blocks automatic edits in yolo mode/);
  assert.equal(highYolo.banner.tone, "warn");

  const highReview = labelPolicy({
    status: "available",
    label: { name: "Board Only" },
    mode: "review",
    threshold: "",
  });
  assert.equal(highReview.restricted, true);
  assert.match(highReview.note, /unrecognised label treated as Confidential/);
  assert.match(highReview.note, /require typing DELETE/);

  const defaultCall = labelPolicy();
  assert.equal(defaultCall.restricted, false);
});

test("labelFromOffice handles absent API, success, unknown label tooltip, failure, throw, and timeout", async () => {
  assert.equal(labelFromOffice(null).status, "unavailable");
  assert.equal(labelFromOffice({ context: {} }).status, "unavailable");

  const ok = labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync(cb) {
          cb({ status: "succeeded", value: { id: "1", name: "Confidential" } });
        },
      },
    },
  });
  assert.equal(ok.status, "pending");
  const resolved = await ok.promise;
  assert.equal(resolved.status, "available");
  assert.equal(resolved.label.name, "Confidential");

  const unknownRes = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync(cb) {
          cb({ status: "succeeded", value: { name: "Eyes Only" } });
        },
      },
    },
  }).promise;
  assert.equal(unknownRes.status, "available");
  assert.match(unknownRes.label.tooltip, /ranked as Confidential/);

  const emptyRes = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync(cb) {
          cb({ status: "succeeded", value: null });
        },
      },
    },
  }).promise;
  assert.equal(emptyRes.status, "available");
  assert.equal(emptyRes.label, null);

  const failedRes = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync(cb) {
          cb({ status: "failed", error: { message: "denied" } });
        },
      },
    },
  }).promise;
  assert.equal(failedRes.status, "unavailable");
  assert.equal(failedRes.reason, "denied");

  const failedNoMsg = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync(cb) {
          cb(null);
        },
      },
    },
  }).promise;
  assert.equal(failedNoMsg.status, "unavailable");

  const thrownRes = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync() {
          throw new Error("boom");
        },
      },
    },
  }).promise;
  assert.equal(thrownRes.status, "unavailable");
  assert.equal(thrownRes.reason, "boom");

  const thrownBlank = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync() {
          throw {};
        },
      },
    },
  }).promise;
  assert.equal(thrownBlank.status, "unavailable");

  const timedOut = await labelFromOffice(
    {
      context: {
        sensitivityLabels: {
          getAsync() {
            /* never calls back */
          },
        },
      },
    },
    { timeoutMs: 15 },
  ).promise;
  assert.equal(timedOut.status, "unavailable");
  assert.match(timedOut.reason, /Timed out/);

  const customTipRes = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync(cb) {
          cb({ status: "succeeded", value: { name: "Eyes Only", tooltip: "Preset tip" } });
        },
      },
    },
  }).promise;
  assert.equal(customTipRes.label.tooltip, "Preset tip");

  // Double callback is safely ignored
  const doubleCb = await labelFromOffice({
    context: {
      sensitivityLabels: {
        getAsync(cb) {
          cb({ status: "succeeded", value: { name: "Public" } });
          cb({ status: "succeeded", value: { name: "Confidential" } });
        },
      },
    },
  }).promise;
  assert.equal(doubleCb.label.name, "Public");
});
