// Tests for scripts/history.mjs — the encrypted conversation & changelog archive CLI.

import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import {
  HISTORY_DIR,
  historyDirPath,
  historyFilePath,
  listEncryptedArchives,
  main,
  parseArgs,
  writeEncryptedArchive,
} from "../scripts/history.mjs";
import { HISTORY_SCHEMA, exportHistoryJson, normaliseRecord } from "../src/core/history.js";

function withTempHome(fn) {
  const home = mkdtempSync(join(tmpdir(), "llm-office-history-cli-"));
  return Promise.resolve()
    .then(() => fn(home))
    .finally(() => rmSync(home, { recursive: true, force: true }));
}

function capture() {
  let out = "";
  let err = "";
  return {
    io: {
      out: { write: (s) => (out += String(s)) },
      err: { write: (s) => (err += String(s)) },
    },
    get out() {
      return out;
    },
    get err() {
      return err;
    },
  };
}

function sampleRecord(overrides = {}) {
  return normaliseRecord({
    id: overrides.id ?? "conv-2026-01",
    host: overrides.host ?? "excel",
    docId: overrides.docId ?? "doc-sales",
    createdAt: overrides.createdAt ?? "2026-06-01T10:00:00.000Z",
    updatedAt: overrides.updatedAt ?? "2026-06-01T11:00:00.000Z",
    transcript: overrides.transcript ?? [
      { kind: "user", rawPrompt: "Summarise Q1", text: "Summarise Q1" },
      { kind: "warning", text: "Calculation may be stale" },
      { kind: "assistant", text: "Revenue rose 12%." },
    ],
    journal: overrides.journal ?? [
      {
        at: "2026-06-01T10:05:00.000Z",
        verb: "excel.write_range",
        summary: "Write totals to B10",
        status: "applied",
      },
    ],
    ...overrides,
  });
}

test("historyDirPath and historyFilePath validate ids and resolve under state dir", () => {
  assert.equal(HISTORY_DIR, "history");
  assert.ok(historyDirPath().endsWith(join(".llm-office", "history")));
  assert.equal(historyDirPath("/tmp/h"), join("/tmp/h", ".llm-office", "history"));
  assert.equal(historyFilePath("/tmp/h", "abc-123"), join("/tmp/h", ".llm-office", "history", "abc-123.json"));
  assert.throws(() => historyFilePath("/tmp/h", ""), /invalid conversation id/);
  assert.throws(() => historyFilePath("/tmp/h", null), /invalid conversation id/);
  assert.throws(() => historyFilePath("/tmp/h", "../escape"), /invalid conversation id/);
});

test("parseArgs handles all flags, inline values, missing values, and unknown options", () => {
  const def = parseArgs([]);
  assert.equal(def.command, "list");
  assert.deepEqual(def.problems, []);

  const parsed = parseArgs([
    "import",
    "in.json",
    "--home=/tmp/x",
    "--host",
    "EXCEL",
    "--doc=d1",
    "--passphrase-env",
    "P1",
    "--reencrypt-passphrase-env=P2",
    "--out-passphrase-env",
    "P3",
    "--changelog-only",
    "--dry-run",
    "--json",
    "-h",
  ]);
  assert.equal(parsed.command, "import");
  assert.deepEqual(parsed.positional, ["import", "in.json"]);
  assert.equal(parsed.home, "/tmp/x");
  assert.equal(parsed.host, "excel");
  assert.equal(parsed.doc, "d1");
  assert.equal(parsed.passphraseEnv, "P1");
  assert.equal(parsed.reencryptPassphraseEnv, "P2");
  assert.equal(parsed.outPassphraseEnv, "P3");
  assert.equal(parsed.changelogOnly, true);
  assert.equal(parsed.dryRun, true);
  assert.equal(parsed.json, true);
  assert.equal(parsed.help, true);
  assert.deepEqual(parsed.problems, []);

  const bad = parseArgs(["list", "--home", "--host", "--unknown", "--help"]);
  assert.equal(bad.help, true);
  assert.equal(bad.problems.length, 3);
  assert.match(bad.problems[0], /--home needs a value/);
  assert.match(bad.problems[1], /--host needs a value/);
  assert.match(bad.problems[2], /unknown option: --unknown/);
});

test("listEncryptedArchives skips non-files, non-json, malformed, and wrong-schema files and fills defaults", async () => {
  await withTempHome(async (home) => {
    assert.deepEqual(listEncryptedArchives(home), []);
    // Also check default homedir() branch without touching real files
    assert.ok(Array.isArray(listEncryptedArchives()));

    const dir = historyDirPath(home);
    mkdirSync(join(dir, "subdir.json"), { recursive: true });
    writeFileSync(join(dir, "notes.txt"), "ignore");
    writeFileSync(join(dir, "broken.json"), "{not-json");
    writeFileSync(join(dir, "other.json"), JSON.stringify({ schema: "other" }));
    writeFileSync(join(dir, "minimal.json"), JSON.stringify({ schema: HISTORY_SCHEMA }));
    writeFileSync(join(dir, "meta-empty.json"), JSON.stringify({ schema: HISTORY_SCHEMA, meta: {} }));

    const r1 = sampleRecord({ id: "conv-older", updatedAt: "2026-01-01T00:00:00.000Z" });
    const r2 = sampleRecord({ id: "conv-newer", host: "word", docId: "doc-memo", updatedAt: "2026-08-01T00:00:00.000Z" });
    const f1 = await writeEncryptedArchive(home, r1);
    await writeEncryptedArchive(home, r2, { passphrase: "secret" });
    assert.equal(statSync(f1).mode & 0o777, 0o600);

    const items = listEncryptedArchives(home);
    assert.equal(items.length, 4);
    assert.equal(items[0].id, "conv-newer");
    assert.equal(items[0].locked, true);
    assert.equal(items[1].id, "conv-older");
    assert.equal(items[1].locked, false);
    const minimal = items.find((i) => i.id === "minimal");
    assert.equal(minimal.host, "office");
    assert.equal(minimal.docId, "unknown");
    assert.equal(minimal.turns, 0);
    assert.equal(minimal.changes, 0);
    assert.equal(minimal.kdf, "opaque-v1");
  });
});

test("CLI help, problem reporting, unknown command, and default homedir handling", async () => {
  const c1 = capture();
  assert.equal(await main(["help"], { ...c1.io, env: {} }), 0);
  assert.match(c1.out, /llm-office history/);

  const c2 = capture();
  assert.equal(await main(["--help"], { ...c2.io, env: {} }), 0);
  assert.match(c2.out, /llm-office history/);

  const c3 = capture();
  assert.equal(await main(["--bogus"], { ...c3.io, env: {} }), 1);
  assert.match(c3.err, /unknown option: --bogus/);

  const c4 = capture();
  assert.equal(await main(["bogus", "--home", "/tmp"], { ...c4.io, env: {} }), 1);
  assert.match(c4.err, /unknown command/);

  // Default homedir when --home is omitted
  const c5 = capture();
  assert.equal(await main(["list", "--json"], { ...c5.io, env: {} }), 0);
  assert.ok(JSON.parse(c5.out).dir.endsWith(join(".llm-office", "history")));
});

test("CLI list supports empty state, filters, plain text, and --json", async () => {
  await withTempHome(async (home) => {
    const empty = capture();
    assert.equal(await main(["list", "--home", home], { ...empty.io, env: {} }), 0);
    assert.match(empty.out, /no encrypted conversations stored yet/);

    await writeEncryptedArchive(home, sampleRecord({ id: "conv-a", host: "excel", docId: "doc-1" }));
    await writeEncryptedArchive(home, sampleRecord({ id: "conv-b", host: "word", docId: "doc-2" }), { passphrase: "pw" });

    const all = capture();
    assert.equal(await main(["list", "--home", home], { ...all.io, env: {} }), 0);
    assert.match(all.out, /conv-a.*\[aes-gcm\]/);
    assert.match(all.out, /conv-b.*\[passphrase\]/);

    const filtered = capture();
    assert.equal(await main(["list", "--home", home, "--host", "word", "--doc", "doc-2", "--json"], { ...filtered.io, env: {} }), 0);
    const parsed = JSON.parse(filtered.out);
    assert.equal(parsed.count, 1);
    assert.equal(parsed.conversations[0].id, "conv-b");
  });
});

test("CLI show handles full output, --changelog-only, --json, passphrase, and error paths", async () => {
  await withTempHome(async (home) => {
    const missingId = capture();
    assert.equal(await main(["show", "--home", home], { ...missingId.io, env: {} }), 1);
    assert.match(missingId.err, /show needs a conversation id/);

    const badId = capture();
    assert.equal(await main(["show", "../bad", "--home", home], { ...badId.io, env: {} }), 1);
    assert.match(badId.err, /invalid conversation id/);

    const missingEnv = capture();
    assert.equal(await main(["show", "conv-1", "--home", home, "--passphrase-env", "NO_SUCH_VAR"], { ...missingEnv.io, env: {} }), 1);
    assert.match(missingEnv.err, /NO_SUCH_VAR is empty or unset/);

    const notFound = capture();
    assert.equal(await main(["show", "conv-none", "--home", home], { ...notFound.io, env: {} }), 1);
    assert.match(notFound.err, /no conversation archive found/);

    await writeEncryptedArchive(home, sampleRecord({ id: "conv-locked" }), { passphrase: "open-sesame" });

    const wrongPass = capture();
    assert.equal(await main(["show", "conv-locked", "--home", home, "--passphrase-env", "PW"], { ...wrongPass.io, env: { PW: "wrong" } }), 1);
    assert.match(wrongPass.err, /error:/);

    const full = capture();
    assert.equal(await main(["show", "conv-locked", "--home", home, "--passphrase-env", "PW"], { ...full.io, env: { PW: "open-sesame" } }), 0);
    assert.match(full.out, /## Transcript/);
    assert.match(full.out, /### User/);
    assert.match(full.out, /### Warning/);
    assert.match(full.out, /### Assistant/);

    const clOnly = capture();
    assert.equal(await main(["show", "conv-locked", "--home", home, "--passphrase-env", "PW", "--changelog-only"], { ...clOnly.io, env: { PW: "open-sesame" } }), 0);
    assert.doesNotMatch(clOnly.out, /## Transcript/);

    const asJson = capture();
    assert.equal(await main(["show", "conv-locked", "--home", home, "--passphrase-env", "PW", "--json"], { ...asJson.io, env: { PW: "open-sesame" } }), 0);
    assert.equal(JSON.parse(asJson.out).id, "conv-locked");
  });
});

test("CLI import and export handle dry-run, re-encryption, and error paths", async () => {
  await withTempHome(async (home) => {
    const noSrc = capture();
    assert.equal(await main(["import", "--home", home], { ...noSrc.io, env: {} }), 1);
    assert.match(noSrc.err, /import needs a JSON archive file path/);

    const badSrc = capture();
    assert.equal(await main(["import", join(home, "missing.json"), "--home", home], { ...badSrc.io, env: {} }), 1);
    assert.match(badSrc.err, /error:/);

    const srcFile = join(home, "source.json");
    const rec = sampleRecord({ id: "conv-io" });
    writeFileSync(srcFile, await exportHistoryJson(rec, { passphrase: "in-pw" }), "utf8");

    const impDry = capture();
    assert.equal(
      await main(["import", srcFile, "--home", home, "--passphrase-env", "IN_PW", "--dry-run"], { ...impDry.io, env: { IN_PW: "in-pw" } }),
      0,
    );
    assert.match(impDry.out, /\[dry-run\] would store encrypted archive conv-io/);
    assert.equal(existsSync(historyFilePath(home, "conv-io")), false);

    // Import and re-encrypt with a new passphrase
    const impReal = capture();
    assert.equal(
      await main(
        ["import", srcFile, "--home", home, "--passphrase-env", "IN_PW", "--reencrypt-passphrase-env", "OUT_PW"],
        { ...impReal.io, env: { IN_PW: "in-pw", OUT_PW: "stored-pw" } },
      ),
      0,
    );
    assert.match(impReal.out, /Stored encrypted conversation conv-io/);

    // Import keeping original passphrase (no reencryptPassphraseEnv)
    const impSame = capture();
    assert.equal(
      await main(["import", srcFile, "--home", home, "--passphrase-env", "IN_PW"], { ...impSame.io, env: { IN_PW: "in-pw" } }),
      0,
    );
    assert.match(impSame.out, /Stored encrypted conversation conv-io/);

    // Export errors
    const expMissingArgs = capture();
    assert.equal(await main(["export", "conv-io", "--home", home], { ...expMissingArgs.io, env: {} }), 1);
    assert.match(expMissingArgs.err, /export needs <id> <out\.json>/);

    const expMissingFile = capture();
    assert.equal(await main(["export", "conv-none", join(home, "out.json"), "--home", home], { ...expMissingFile.io, env: {} }), 1);
    assert.match(expMissingFile.err, /no conversation archive found/);

    // Export dry-run
    const outFile = join(home, "exported.json");
    const expDry = capture();
    assert.equal(
      await main(["export", "conv-io", outFile, "--home", home, "--passphrase-env", "IN_PW", "--dry-run"], {
        ...expDry.io,
        env: { IN_PW: "in-pw" },
      }),
      0,
    );
    assert.match(expDry.out, /\[dry-run\] would export encrypted conv-io/);
    assert.equal(existsSync(outFile), false);

    // Export with new passphrase and without new passphrase
    const expNew = capture();
    assert.equal(
      await main(
        ["export", "conv-io", outFile, "--home", home, "--passphrase-env", "IN_PW", "--out-passphrase-env", "EXP_PW"],
        { ...expNew.io, env: { IN_PW: "in-pw", EXP_PW: "exp-pw" } },
      ),
      0,
    );
    assert.match(expNew.out, /Exported encrypted archive conv-io/);
    assert.ok(readFileSync(outFile, "utf8").includes(HISTORY_SCHEMA));

    const expSame = capture();
    assert.equal(
      await main(["export", "conv-io", outFile, "--home", home, "--passphrase-env", "IN_PW"], {
        ...expSame.io,
        env: { IN_PW: "in-pw" },
      }),
      0,
    );
    assert.match(expSame.out, /Exported encrypted archive conv-io/);
  });
});

test("CLI delete and clear handle dry-run, singular/plural, missing files, and invalid ids", async () => {
  await withTempHome(async (home) => {
    const delNoId = capture();
    assert.equal(await main(["delete", "--home", home], { ...delNoId.io, env: {} }), 1);
    assert.match(delNoId.err, /delete needs a conversation id/);

    const delBadId = capture();
    assert.equal(await main(["delete", "../bad", "--home", home], { ...delBadId.io, env: {} }), 1);
    assert.match(delBadId.err, /invalid conversation id/);

    const delMissing = capture();
    assert.equal(await main(["delete", "conv-missing", "--home", home], { ...delMissing.io, env: {} }), 1);
    assert.match(delMissing.err, /no conversation archive found/);

    const clearEmpty = capture();
    assert.equal(await main(["clear", "--home", home], { ...clearEmpty.io, env: {} }), 0);
    assert.match(clearEmpty.out, /No encrypted conversations/);

    await writeEncryptedArchive(home, sampleRecord({ id: "conv-one" }));

    const delDry = capture();
    assert.equal(await main(["delete", "conv-one", "--home", home, "--dry-run"], { ...delDry.io, env: {} }), 0);
    assert.match(delDry.out, /\[dry-run\] would delete/);
    assert.equal(existsSync(historyFilePath(home, "conv-one")), true);

    const clearOneDry = capture();
    assert.equal(await main(["clear", "--home", home, "--dry-run"], { ...clearOneDry.io, env: {} }), 0);
    assert.match(clearOneDry.out, /\[dry-run\] would remove 1 encrypted conversation archive\./);

    const delReal = capture();
    assert.equal(await main(["delete", "conv-one", "--home", home], { ...delReal.io, env: {} }), 0);
    assert.match(delReal.out, /Deleted/);
    assert.equal(existsSync(historyFilePath(home, "conv-one")), false);

    await writeEncryptedArchive(home, sampleRecord({ id: "conv-1" }));
    await writeEncryptedArchive(home, sampleRecord({ id: "conv-2" }));
    const clearTwo = capture();
    assert.equal(await main(["clear", "--home", home], { ...clearTwo.io, env: {} }), 0);
    assert.match(clearTwo.out, /Removed 2 encrypted conversation archives\./);
    assert.deepEqual(listEncryptedArchives(home), []);
  });
});

test("scripts/history.mjs executes cleanly as a standalone CLI entry point", () => {
  const out = execFileSync(process.execPath, ["scripts/history.mjs", "help"], { encoding: "utf8" });
  assert.match(out, /llm-office history/);
});
