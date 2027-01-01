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

test("the pages start with the setup of the workbook that was open, and the new one opens", options, () => withTui(30, (repository) => {
  japaneseWorkbook(repository, "N4");
  repository.createWorkbook("English", "English", "EN");
}, async ({ key, directory }) => {
  await key(UP, /> \+ New workbook/);
  let text = await key(ENTER, /What is the workbook called\?/);
  assert.match(text, /│ +Your workbooks/);
  assert.match(text, /N4 +1 word/);
  await key(ENTER, /Type a name first/);
  await key("N4", /You already have a workbook with this name/); // Only a note.
  await key("\x7f", /> N /);
  await key("3", /> N3/);
  text = await key(ENTER, /Name ✓ ── Language ── Copy/);
  assert.match(text, /> Japanese +1 workbook to copy/);
  text = await key(ENTER, /> N4 +1 meaning, 1 tag, 30 a day/);
  assert.match(text, /│ +Word list/); // The preview, beside the question.
  assert.match(text, /Level +1 tag/);
  text = await key(DOWN, /> Don't copy +the usual setup for Japanese/);
  assert.match(text, /Part of Speech +\d+ tags/); // It follows the choice.
  await key(UP, /> N4/);
  text = await key(ENTER, /Which meanings does each word have\?/);
  assert.match(text, /> 1 +English +● shown +primary/);
  assert.match(text, /Copied from N4\./);
  text = await key(SAVE, /> Create/);
  assert.match(text, /Tags ✓ ── Create/);
  assert.match(text, /Copy setup +N4/);
  assert.match(text, /Tags +Level, 1 tag/);
  assert.match(text, /Daily goal +30 words per day/);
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

test("another language skips the Copy page, and changes to each setup are kept", options, () => withTui(24, (repository) => {
  japaneseWorkbook(repository, "N4");
}, async ({ key, directory }) => {
  await key(DOWN, /> \+ New workbook/);
  await key(ENTER, /What is the workbook called\?/);
  await key("Travel", /> Travel/);
  await key(ENTER, /> Japanese/);
  await key(DOWN, /> English/);
  let text = await key(ENTER, /Which meanings does each word have\?/);
  assert.match(text, /Copy – ── Meanings/);
  assert.match(text, /Filled in for you\./);
  await key(DOWN, /> \+ Add meaning/);
  await key(ENTER, /New meaning: type a name/);
  await key("Chinese", /> 2 +Chinese +○ hidden +new/);
  await key(ENTER, /> 2 +Chinese +○ hidden +\n/);
  await key("p", /Chinese is the primary meaning now\./);
  text = await key(DOWN, /> 2 +Meaning/);
  assert.match(text, /1 +Chinese +○ hidden +primary/);
  await key(LEFT, /> English/); // Past the Copy page.
  await key(UP, /> Japanese/);
  await key(ENTER, /> N4/);
  text = await key(ENTER, /> 1 +English/);
  assert.doesNotMatch(text, /Chinese/);
  await key(LEFT, /> N4/);
  await key(LEFT, /> Japanese/);
  await key(DOWN, /> English/);
  await key(ENTER, /> 1 +Chinese/);

  text = await key(RIGHT, /> English +● shown +the word/);
  assert.doesNotMatch(text, /Meaning {2}/); // Those have their own page.
  for (let index = 0; index < 30 && !/> \+ Add optional/.test(text); index++) text = await key(DOWN, /Esc leave/);
  await key(ENTER, /New optional attribute: type a name/);
  await key("Note", /> Note/);
  await key(SAVE, /Press Enter to keep this edit/);
  await key(ENTER, /> Note +○ hidden/);
  await key("d", /Delete Note\?/);
  await key("n", /Enter rename/);
  await key(SAVE, /Create Travel\?/);
  for (const row of [/> Daily goal/, /> Tags/, /> Fields +Example Sentence 1-5, \+3/, /> Meanings +Chinese, Meaning/, /> Copy setup +Nothing to copy yet/]) await key(UP, row);
  await key(ENTER, /You have no English workbook to copy yet\./);
  await key(DOWN, /> Meanings/);
  await key(ENTER, /> 1 +Chinese/); // Enter opens the page of a row.
  await key(SAVE, /> Create/);
  await key(UP, /> Daily goal +No goal/);
  await key(ENTER, /Leave empty for no goal/);
  await key("12", /> Daily goal +12/);
  await key(ENTER, /> Daily goal +12 words per day/);
  text = await key(SAVE, /Esc menu/);
  assert.match(text, /Travel/);
  read(directory, (repository) => {
    const workbook = repository.listWorkbooks().find(({ name }) => name === "Travel")!;
    assert.deepEqual(workbook.meaningAttributes.map(({ label }) => label), ["Chinese", "Meaning"]);
    assert.equal(workbook.metadataAttributes.filter(({ label }) => label === "Note").length, 1);
    assert.deepEqual([workbook.vocabularyLanguageCode, workbook.dailyGoal], ["EN", 12]);
  });
}));

test("leaving asks first when something was typed", options, () => withTui(24, () => {}, async ({ key, directory }) => {
  await key(ENTER, /What is the workbook called\?/);
  await key(ESC, /A workbook holds/);
  await key(ENTER, /What is the workbook called\?/);
  await key("Topic", /> Topic/);
  await key(SAVE, /Create Topic\?/);
  await key(LEFT, /> Part of Speech/);
  await key(DOWN, /> +その他|> +\S+/);
  const text = await key(ESC, /Leave without creating it\?/);
  assert.match(text, /Topic and its setup won't be saved\.\s+> Continue/);
  await key(ENTER, /Which tags can a word have\?/);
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
