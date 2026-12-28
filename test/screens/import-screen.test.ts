import assert from "node:assert/strict";
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { DOWN, ENTER, ESC, RIGHT, UP, withTui } from "../support/tui.js";

const CTRL_S = "\x13"; const CTRL_U = "\x15"; const LEFT = "\x1b[D";
const options = { timeout: 60_000 };
const label = { word: "Vocabulary", meaning: "Primary Meaning" };
const record = (word: string, meaning?: string) => [`${label.word}: ${word}`, ...(meaning === undefined ? [] : [`${label.meaning}: ${meaning}`])].join("\n");

function inDatabase<T>(directory: string, read: (repository: VocabularyRepository) => T): T {
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { return read(repository); } finally { repository.close(); }
}

test("the import screen explains changes, applies choices, and saves with Ctrl+S", options, () => withTui(24, (repository, directory) => {
  const file = join(directory, "words.txt");
  const workbook = repository.setWorkbookImportFilePath(repository.createWorkbook("Import").id, file);
  for (const word of ["existing", "cleared"]) repository.addEntry(workbook.id, word, "old");
  const id = repository.listEntries(workbook.id)[0].id;
  repository.completePracticeSession(workbook.id, [{ entryId: id, answers: [false, true] }], "2026-10-25");
  writeFileSync(file, [record("existing", "new"), record("cleared"), "Vocabulry: typo", ...Array.from({ length: 10 }, (_, index) => record(`word${index}`, "meaning"))].join("\n\n"));
}, async ({ key, directory }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/import", /import/);
  let text = await key(ENTER, /All 13 .*New 10 .*Changed 2 .*Unchanged 0 .*Problems 1/);
  assert.match(text, /opens first in \/import/);
  assert.doesNotMatch(text, /Remember file/);
  assert.match(text, /‹ Keep ›  for 2 changed words/);
  assert.match(text, /adds 10 words, updates 2, and leaves 0 unchanged/);
  assert.match(text, /Updates clear 1 value missing from the file/);
  assert.match(text, /Skips 1 record/);
  text = await key(DOWN, /Replaces 1 value\n\s+Primary Meaning\s+- old\s*\n\s+\+ new/);
  assert.match(text, /> \[x\] existing/);
  assert.match(await key(DOWN, /Clears 1 value\n\s+Primary Meaning\s+- old/), /cleared .*Changed, clears/);
  text = await key(DOWN, /Line 6: unknown field "Vocabulry"\. Did you mean "Vocabulary"\?/);
  assert.match(text, /missing required field "Vocabulary"/);
  assert.doesNotMatch(text, /Space/);
  // Enter shows details instead of importing.
  await key(ENTER, /Enter\/Esc back/);
  await key(ESC, /3\/13/);
  await key(DOWN, /4\/13/);
  assert.match(await key(" ", /Left out of this import/), /\[ \] word0/);
  await key(RIGHT, /1[0-3]\/13/);
  await key(LEFT, /[2-5]\/13/);
  assert.equal(inDatabase(directory, (repository) => repository.countEntries(repository.listWorkbooks()[0].id)), 2);
  await key(CTRL_S, /Added 9, updated 2, unchanged 0, skipped 1, left out 1\./);
  inDatabase(directory, (repository) => {
    const entries = repository.listEntries(repository.listWorkbooks()[0].id);
    assert.equal(entries.length, 11);
    assert.deepEqual(entries.slice(0, 2).map((entry) => entry.meaning), ["new", ""]);
    assert.equal(entries[0].testCount, 2);
    assert.ok(!entries.some((entry) => entry.vocabulary === "word0"));
  });
}));

test("/import opens a quoted path, reloads fixes, resets test data, and remembers the file", options, () => withTui(24, (repository, directory) => {
  const workbook = repository.createWorkbook("Import");
  const entry = repository.addEntry(workbook.id, "word", "old");
  repository.completePracticeSession(workbook.id, [{ entryId: entry.id, answers: [true] }], "2026-10-25");
  writeFileSync(join(directory, "my words.txt"), "broken");
  writeFileSync(join(directory, "other.txt"), record("other", "x"));
}, async ({ key, directory }) => {
  const file = join(directory, "my words.txt");
  await key(ENTER, /Page 1\/1/);
  await key(`/import "${file}"`, /words\.txt/);
  await key(ENTER, /Skips 1 record/);
  assert.match(await key(CTRL_S, /There is nothing to import/), /Import - Import/);
  writeFileSync(file, record("word", "new"));
  await key("r", /‹ Keep ›  for 1 changed word/);
  await key(UP, /> Test data/);
  await key(" ", /‹ Reset ›  1 changed word will start as untested/);
  await key(UP, /> Remember file/);
  await key(" ", /‹ On ›/);
  // A path that cannot be loaded leaves the open file in place.
  await key(UP, /Enter load file/);
  await key(CTRL_U, />\s+File\s*\n/);
  await key(join(directory, "none.txt"), /none\.txt/);
  assert.match(await key(ENTER, /Could not load/), /All 1 .*Changed 1/);
  await key(ESC, /my words\.txt/);
  await key(CTRL_S, /Added 0, updated 1, unchanged 0\./);
  inDatabase(directory, (repository) => {
    const [workbook] = repository.listWorkbooks();
    assert.equal(workbook.importFilePath, file);
    const [entry] = repository.listEntries(workbook.id);
    assert.deepEqual([entry.meaning, entry.testCount], ["new", 0]);
  });
  await key("/import", /import/);
  await key(ENTER, /Unchanged 1/);
  await key(ESC, /Import cancelled\. No entries were written\./);
}));

test("a wide terminal shows changes beside the list", options, () => withTui(40, (repository, directory) => {
  const file = join(directory, "words.txt");
  const workbook = repository.setWorkbookImportFilePath(repository.createWorkbook("Import").id, file);
  repository.addEntry(workbook.id, "word", "old value");
  writeFileSync(file, [record("word", "old value, extended"), record("added", "x")].join("\n\n"));
}, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/import", /import/);
  assert.match(await key(ENTER, /All 2/), /Status\s+│\s+Ctrl\+S adds 1 word, updates 1/);
  const text = await key(DOWN, /> \[x\] word/);
  assert.match(text, /Status\s+│\s+word  Line 1/);
  assert.match(text, /│\s+Primary Meaning\s+- old value\s*\n.*│\s+\+ old value, extended/);
  assert.match(await key(DOWN, /> \[x\] added/), /│\s+Adds a new word with 1 value/);
}, 160));
