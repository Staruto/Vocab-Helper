import assert from "node:assert/strict";
import { join } from "node:path";
import { test } from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { defaultSetup, setupConfiguration, WORKBOOK_LANGUAGES } from "../../src/domain/workbook-setup.js";
import { DOWN, ENTER, ESC, LEFT, RIGHT, UP, withTui } from "../support/tui.js";

const options = { timeout: 45_000 };
const SAVE = "\x13";

function read<T>(directory: string, query: (repository: VocabularyRepository) => T): T {
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { return query(repository); } finally { repository.close(); }
}
function japaneseWorkbook(repository: VocabularyRepository, name: string) {
  const [japanese] = WORKBOOK_LANGUAGES;
  const setup = defaultSetup(japanese);
  const workbook = repository.createConfiguredWorkbook(setupConfiguration(name, japanese, { ...setup, tagTypes: [{ name: "Level", visible: true, tags: [{ name: "easy" }] }] }), { dailyGoal: 30 });
  repository.setWorkbookListOrder(workbook.id, "error_desc");
  repository.addEntry(workbook.id, "机", "desk");
  return workbook;
}

test("a name is enough to create a workbook like the one that was open, and it opens", options, () => withTui(30, (repository) => {
  japaneseWorkbook(repository, "N4");
  repository.createWorkbook("English", "English", "EN");
}, async ({ key, directory }) => {
  await key(UP, /> \+ New workbook/);
  let text = await key(ENTER, /> Name /);
  assert.match(text, /Language +‹ Japanese ›/);
  assert.match(text, /Copy setup +‹ N4 ›/);
  assert.match(text, /Copied from N4/);
  assert.match(text, /Tags +Level, 1 tag/);
  assert.match(text, /Daily goal +30 words per day/);
  assert.match(text, /│ +Every word has/); // The preview, beside the form.
  assert.match(await key(SAVE, /Type a name first/), /> Name /);
  await key("N4", /You already have a workbook with this name/); // Only a note.
  await key("\x7f", /> Name +N /);
  await key("3", /> Name +N3/);
  for (const row of [/> Language/, /> Copy setup/, /> Create/]) await key(ENTER, row);
  text = await key(ENTER, /Esc menu/);
  assert.match(text, /N3/);
  assert.match(text, /0\/30/);
  await key(ESC, /> N3 /);
  read(directory, (repository) => {
    const [first, second] = ["N4", "N3"].map((name) => repository.listWorkbooks().find((workbook) => workbook.name === name)!);
    assert.equal(repository.getCurrentWorkbookId(), second.id);
    assert.deepEqual([second.dailyGoal, second.listOrder, second.wordCount], [30, "error_desc", 0]);
    assert.equal(first.wordCount, 1);
    assert.equal(repository.listTagTypes(second.id)[0].name, "Level");
  });
}, 120));

test("another language starts with its own setup, and changes to each one are kept", options, () => withTui(24, (repository) => {
  japaneseWorkbook(repository, "N4");
}, async ({ key, directory }) => {
  await key(DOWN, /> \+ New workbook/);
  await key(ENTER, /> Name /);
  await key("Travel", /Travel/);
  await key(DOWN, /> Language/);
  let text = await key(RIGHT, /‹ English ›/);
  assert.match(text, /Copy setup +Nothing to copy yet/);
  assert.match(text, /Filled in for you/);
  await key(DOWN, /> Fields/); // Skips the row that has nothing to choose.
  await key(ENTER, /New workbook - Fields/);
  await key(DOWN, /> +Meaning/);
  await key("a", /New meaning: type a name/);
  await key("Chinese", /> +Chinese/);
  await key(ENTER, /> Chinese/);
  await key(ESC, /> Fields +2 meanings/);
  await key(UP, /> Language/);
  text = await key(LEFT, /‹ Japanese ›/);
  assert.match(text, /Fields +1 meaning,/);
  text = await key(RIGHT, /‹ English ›/);
  assert.match(text, /Fields +2 meanings/);
  for (const row of [/> Fields/, /> Tags/, /> Daily goal/]) await key(DOWN, row);
  await key("0", /> Daily goal +0/);
  await key(SAVE, /positive whole number/);
  await key("\x15", /> Daily goal +No goal/);
  await key("12", /> Daily goal +12/);
  text = await key(SAVE, /Esc menu/);
  assert.match(text, /Travel/);
  read(directory, (repository) => {
    const workbook = repository.listWorkbooks().find(({ name }) => name === "Travel")!;
    assert.deepEqual(workbook.meaningAttributes.map(({ label }) => label), ["Meaning", "Chinese"]);
    assert.deepEqual([workbook.vocabularyLanguageCode, workbook.dailyGoal], ["EN", 12]);
  });
}));

test("leaving asks first when something was typed", options, () => withTui(24, () => {}, async ({ key, directory }) => {
  let text = await key(ENTER, /> Name /);
  assert.doesNotMatch(text, /Copy setup/); // There is no workbook yet.
  await key(ESC, /A workbook holds/);
  await key(ENTER, /> Name /);
  await key("Topic", /> Name +Topic/);
  text = await key(ESC, /Leave without creating it\?/);
  assert.match(text, /Topic and its setup won't be saved\.\s+> Continue/);
  await key(ENTER, /> Name +Topic/);
  await key(ESC, /> Continue/);
  await key(DOWN, /> Leave/);
  await key(ENTER, /A workbook holds/);
  read(directory, (repository) => assert.equal(repository.listWorkbooks().length, 0));
}));

test("Ctrl+E in the menu opens the settings, where a workbook is renamed", options, () => withTui(24, (repository) => {
  repository.createWorkbook("First");
  repository.createWorkbook("Second");
}, async ({ key, directory }) => {
  await key(DOWN, /> Second/);
  assert.match(await key("\x05", /Settings - Second/), /> Name +Second/);
  await key(ENTER, /Enter keep edit/);
  await key("\x15", /> Name/);
  await key(ENTER, /A workbook needs a name/);
  await key("Third", /> Name +Third/);
  await key(ENTER, /> Name \* +Third/);
  await key(SAVE, /Settings - Third/);
  await key(ESC, /←→ tabs/);
  await key(ESC, /> Third/); // Back in the menu, on the same workbook.
  read(directory, (repository) => {
    assert.deepEqual(repository.listWorkbooks().map(({ name }) => name).sort(), ["First", "Third"]);
    assert.equal(repository.listWorkbooks().find(({ id }) => id === repository.getCurrentWorkbookId())?.name, "First"); // Settings don't open it.
  });
}));
