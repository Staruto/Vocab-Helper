import assert from "node:assert/strict";
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { DOWN, ENTER, ESC, RIGHT, UP, withTui } from "../support/tui.js";

const CTRL_P = "\x10"; const CTRL_S = "\x13"; const CTRL_T = "\x14"; const CTRL_U = "\x15";
const options = { timeout: 60_000 };

test("pasted records are previewed, fixed, and imported", options, () => withTui(40, (repository) => {
  repository.addEntry(repository.createWorkbook("Import").id, "連休", "old");
}, async ({ key, directory }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/import", /import/);
  assert.match(await key(ENTER, /No records yet/), /Source +‹ Paste ›/);
  await key(CTRL_P, /Type or paste at least one record first/);
  let text = await key("Vocabulary: 連休\rPrimary Meaning: holidays\r\rVocabulary: 休暇\r\rVocab", /3 records: 1 new, 1 changed, 1 not readable yet/);
  assert.match(text, /4 {2}Vocabulary: 休暇/);
  // Leaving the screen keeps the text, also through other screens.
  await key(ESC, /still has your text/);
  await key("/profile", /profile/);
  await key(ENTER, /Days you practiced/);
  await key(ESC, /Page 1\/1/);
  await key("/import paste", /import paste/);
  await key(ENTER, /3 records/);
  await key("ulary: x", /3 records: 2 new, 1 changed/);
  text = await key(CTRL_P, /All 3 .*New 2 .*Changed 1/);
  assert.match(text, /E edit text/);
  assert.doesNotMatch(text, /Remember file|R reload|   File/);
  await key(DOWN, /- old\s*\n.*\+ holidays/);
  await key("e", /Ctrl\+P preview/);
  await key("\x1b[F!", /連休!/); // The caret starts on the selected record.
  await key("\x7f", /1 changed/);
  await key(CTRL_P, /All 3/);
  await key(CTRL_S, /Added 2, updated 1, unchanged 0\./);
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { assert.deepEqual(repository.listEntries(repository.listWorkbooks()[0].id).map((entry) => [entry.vocabulary, entry.meaning]), [["連休", "holidays"], ["休暇", ""], ["x", ""]]); } finally { repository.close(); }
  await key("/import", /import/);
  await key(ENTER, /No records yet/); // Imported text does not come back.
}, 120));

test("a blank record can be filled in, and the source can be switched", options, () => withTui(24, (repository, directory) => {
  const file = join(directory, "words.txt");
  writeFileSync(file, "Vocabulary: filed");
  repository.setWorkbookImportFilePath(repository.createWorkbook("Import").id, file);
}, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/import", /import/);
  await key(ENTER, /‹ File ›/); // The default file still opens first.
  await key(UP, />\s+File|Enter load file/);
  await key(UP, /> Source/);
  await key(RIGHT, /No records yet/);
  await key(CTRL_T, /1 record: 1 not readable yet/);
  await key("typed", /1 record: 1 new/);
  await key(ENTER, /Primary Meaning/);
  assert.match(await key("value", /Primary Meaning: value/), /1 record: 1 new/);
  await key(UP, /typed/);
  await key(UP, /> Source/);
  assert.match(await key(RIGHT, /‹ File ›/), /filed/);
  assert.match(await key(RIGHT, /‹ Paste ›/), /Vocabulary: typed/);
  await key(CTRL_U, /No records yet/);
}));

test("import defaults saved in settings apply to the next /import", options, () => withTui(24, (repository, directory) => {
  const file = join(directory, "words.txt");
  writeFileSync(file, "Vocabulary: word\nPrimary Meaning: new");
  const workbook = repository.setWorkbookImportFilePath(repository.createWorkbook("Import").id, file);
  repository.addEntry(workbook.id, "word", "old");
}, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/setting", /setting/);
  await key(ENTER, /Daily goal/);
  for (const section of [/Fields that every word/, /Organize tags/, /Default import file/]) await key(RIGHT, section);
  await key(DOWN, /> Source +‹ File ›/);
  await key(" ", /> Source \* +‹ Paste ›/);
  await key(DOWN, /> Default import file/);
  await key(DOWN, /> Test data +‹ Keep ›/);
  await key(" ", /> Test data \* +‹ Reset ›/);
  await key(CTRL_S, /Saved\./);
  await key(ESC, /←→ tabs/);
  await key(ESC, /Page 1\/1/);
  await key("/import", /import/);
  await key(ENTER, /No records yet/);
  await key(UP, /> Source/);
  assert.match(await key(RIGHT, /‹ File ›/), /words\.txt +default file[\s\S]*‹ Reset ›  1 changed word will start as untested/);
}));
