---
title: "A count of the temp directory is a race, not an assertion"
kind: "gotcha"
summary: "Never count entries in the shared temp directory in a test — assert on the one path the run was given, or a parallel test file makes it fail at random."
tags: [testing, flaky, tmpdir, parallel, gotcha]
created: "2026-12-03T22:53:34.301Z"
updated: "2026-12-03T22:53:34.301Z"
---
A test that counts entries in a shared directory before and after — `readdirSync(tmpdir()).filter(name => name.startsWith(prefix)).length` — fails at random, because another test file running in parallel creates and removes its own entries in the same window. The audit test did exactly that and went red with `3 !== 2` while the code under test was correct.

```text
node --test  (one /tmp, several test files in parallel processes)

  audit.test.mjs   before: 2 folders → creates its own → removes it → after: 2   ✓ alone
  another.test.mjs        creates 1 folder in the same window ────────────┐
  audit.test.mjs   after: 3  ← the other test's folder, not a leak        ▼   ✗ in the full run
```

Assert on the one path your test owns. The run knows it: `browserAudit` is handed a `--user-data-dir` in a temp folder, and the subject of the test is whether *that* folder is gone afterwards.

```js
// wrong: the whole temp directory is shared with every other test process
const count = () => readdirSync(tmpdir()).filter((n) => n.startsWith("llm-office-browser-audit-")).length;
const before = count();
await assert.rejects(() => browserAudit({ … }));
assert.equal(count(), before);

// right: the folder this run was given, and nothing else
let profile = null;
await assert.rejects(() =>
  browserAudit({ spawnBrowser: (_cmd, args) => { profile = args.find((a) => a.startsWith("--user-data-dir=")); … } }),
);
assert.equal(existsSync(profile.split("=")[1]), false);
```

## Where this bites here

- `node --test` runs test **files** in parallel processes on one machine and one `/tmp`. Any count, any "newest file", any ordering assumption about `/tmp` is a race.
- The same applies to a port: `startServer({ port: 0 })` and read the port it was given, rather than probing for a free one first.
- The suites that write into a real home directory (`sideload`, `serve`) take `--home` for this reason; a test using the real one races the developer's machine, not just another test.

## The tell

A test that fails only in a full run and passes alone is usually this rather than a bug in the code: check whether it observes anything outside its own temporary directory.
