import assert from "node:assert/strict";
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { localCalendarDay } from "../../src/domain/calendar.js";
import { saveExportFile } from "../../src/domain/export-file.js";

async function withHome(run: (home: string) => Promise<void>): Promise<void> {
  const home = mkdtempSync(join(tmpdir(), "vocabhelper-export-"));
  const saved = { HOME: process.env.HOME, USERPROFILE: process.env.USERPROFILE };
  Object.assign(process.env, { HOME: home, USERPROFILE: home });
  try { await run(home); } finally {
    for (const [name, value] of Object.entries(saved)) { if (value === undefined) delete process.env[name]; else process.env[name] = value; }
    rmSync(home, { recursive: true, force: true });
  }
}

test("an export without a path gets a new file named after the workbook and the day", () => withHome(async (home) => {
  const day = localCalendarDay();
  assert.equal(await saveExportFile("a", "日本語: N5/N4?"), join(home, `日本語 N5 N4 ${day}.txt`)); // Without a downloads folder.
  mkdirSync(join(home, "Downloads"));
  const paths = [await saveExportFile("first", "N5"), await saveExportFile("second", "N5")];
  assert.deepEqual(paths, [`N5 ${day}.txt`, `N5 ${day} (2).txt`].map((name) => join(home, "Downloads", name)));
  assert.deepEqual(paths.map((path) => readFileSync(path, "utf8")), ["first", "second"]);
}));

test("an export to a path never replaces a file, and only writes what /import can open", () => withHome(async (home) => {
  const file = join(home, "my words.txt");
  assert.equal(await saveExportFile("first", "N5", ` "${join(home, "my words")}" `), file);
  await assert.rejects(saveExportFile("second", "N5", file), /my words\.txt already exists\. Choose another name\./);
  await assert.rejects(saveExportFile("x", "N5", join(home, "words.csv")), /must end in \.txt/);
  await assert.rejects(saveExportFile("x", "N5", join(home, "missing", "words.txt")), /The folder of .*words\.txt does not exist/);
  assert.equal(readFileSync(file, "utf8"), "first");
  assert.deepEqual(readdirSync(home), ["my words.txt"]);
}));
