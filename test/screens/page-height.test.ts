import assert from "node:assert/strict";
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { describe, test } from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import { createPresetAttributes } from "../../src/domain/attributes.js";
import { DOWN, ENTER, ESC, RIGHT, UP, withTui } from "../support/tui.js";

const options = { timeout: 45_000 };

function japaneseWorkbook(repository: VocabularyRepository, tagCount = 2) {
  const workbook = repository.createConfiguredWorkbook({
    name: "Height", vocabularyKind: "preset_language", vocabularyLabel: "Word", vocabularyLanguageCode: "JP",
    presetAttributes: createPresetAttributes("JP"), meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }], optionalAttributes: [],
    tagTypes: Array.from({ length: tagCount }, (_, index) => ({ name: `Type${index + 1}`, visible: true, tags: [{ name: `tag${index + 1}` }] })),
  });
  const attributes = Object.fromEntries(workbook.metadataAttributes.filter((field) => field.presetKey?.startsWith("example_sentence")).map((field) => [field.key, "long example ".repeat(12)]));
  repository.addEntry(workbook.id, "word1", "first", ["first"], attributes, repository.listTagTypes(workbook.id).map((type) => type.tags[0].id));
  repository.addEntry(workbook.id, "word2", "second");
  repository.setCurrentWorkbookId(workbook.id);
  return workbook;
}

describe("pages fit the terminal height", { concurrency: true }, () => {
  for (const rows of [24, 14]) {
    test(`workbook menu scrolls to the selection at ${rows} rows`, options, () => withTui(rows, (repository) => {
      for (let index = 1; index <= 20; index++) repository.createWorkbook(`Book${String(index).padStart(2, "0")}`);
      repository.setCurrentWorkbookId(repository.listWorkbooks()[0].id);
    }, async ({ key }) => {
      let text = await key(UP, /more above/); // Wraps to the create row.
      assert.match(text, /VocabHelper/);
      assert.match(text, /^ +> \+ New workbook/m);
      assert.match(text, /Enter create/);
      for (let index = 20; index >= 0; index--) {
        const row = index ? `Book${String(index).padStart(2, "0")}` : "\\+ New workbook";
        text = await key(UP, new RegExp(`> ${row}`));
        assert.equal((text.match(/^ +> /gm) ?? []).length, 1, text);
        assert.match(text, index ? /Enter open/ : /Enter create/);
        assert.equal(/No words yet/.test(text), rows >= 20);
      }
    }));

    test(`entry and practice details scroll at ${rows} rows`, options, () => withTui(rows, (repository) => { japaneseWorkbook(repository); }, async ({ key, resize }) => {
      await key(ENTER, /Page 1\//);
      await key("/view 1", /view 1/);
      let text = await key(ENTER, /↑↓ scroll/);
      assert.match(text, /← +word1 +word2 →/);
      assert.match(text, /Esc back|Ctrl\+E edit/);
      assert.doesNotMatch(text, /Review/);
      text = await key(DOWN, /more above/);
      for (let index = 0; index < 60 && /more below/.test(text); index++) text = await key(DOWN, /↑↓ scroll/);
      assert.match(text, /Review +New/);
      assert.match(text, /word2 →/); // The title stays while the rest scrolls.
      text = await resize(60, /Review +New/);
      assert.doesNotMatch(text, /↑↓ scroll/);
      assert.match(text, /Meaning +first/);
      await resize(rows, /↑↓ scroll/);
      await key("\x05", /Esc\/Ctrl\+S exit/);
      await key(ESC, /↑↓ scroll/);
      await key(ESC, /Page 1\//);
      await key("/test", /test/);
      assert.match(await key(ENTER, /Enter start/), /Test - Height[^]*Mode[^]*Meaning[^]*Sentence[^]*Words[^]*> Start +2 words, 2 questions[^]*Esc back/);
      await key(ENTER, /Question 1 of 2/);
      assert.match(await key(ESC, /Leave this test\?/), /Test - Height[^]*No answers yet[^]*> Continue the test\s+Leave now[^]*Esc continue/);
      await key(ESC, /Question 1 of 2/);
      for (let question = 1; question <= 2; question++) { // Order is random, and only word1 is long.
        await key("wrong", /> wrong/);
        await key(ENTER, /Incorrect!/);
        assert.match(await key(ENTER, /Enter continue/), /Incorrect![\s\S]*word[12]/);
        text = await key("\t", /Enter continue · Esc back/);
        if (/word1/.test(text)) { assert.match(text, /↑↓ scroll/); assert.match(await key(DOWN, /more above/), /Enter continue · Esc back/); }
        await key(ENTER, question === 1 ? /Question 2 of 2/ : /Retry round 1 · question 1 of 2/);
      }
    }));

    test(`every page of a new workbook fits at ${rows} rows`, options, () => withTui(rows, (repository) => { japaneseWorkbook(repository, 20); }, async ({ key }) => {
      await key(UP, /> \+ New workbook/);
      await key(ENTER, /What is the workbook called\?/);
      await key("New", /> New/);
      assert.match(await key(ENTER, /> Japanese +1 workbook to copy/), /Esc leave/);
      assert.match(await key(ENTER, /> Height +1 meaning, 20 tags/), /Don't copy/);
      assert.match(await key(ENTER, /> 1 +Meaning/), /\+ Add meaning/);
      let text = await key(RIGHT, /Which fields does each word have/);
      for (let index = 0; index < 30 && !/> \+ Add optional/.test(text); index++) text = await key(DOWN, /Esc leave/);
      assert.match(text, /> \+ Add optional attribute/);
      text = await key(RIGHT, /Which tags can a word have/);
      for (let index = 0; index < 60 && !/> \+ Add tag type/.test(text); index++) text = await key(DOWN, /Esc leave/);
      assert.match(text, /> \+ Add tag type/);
      assert.match(await key(RIGHT, /> Create/), /Create New\?[^]*Daily goal +No goal[^]*Enter create · ← back · Esc leave/);
      await key(UP, /> Daily goal/);
      await key(ENTER, /Enter keep edit/);
      await key("0", /> Daily goal +0/);
      await key(ENTER, /positive whole number/);
      await key(ESC, /> Daily goal +No goal/);
      assert.match(await key(ESC, /Leave without creating it/), /> Continue\s+Leave\s+↑↓ choose/);
    }));

    test(`settings, tags, profile, and data-loss warnings fit at ${rows} rows`, options, () => withTui(rows, (repository) => {
      japaneseWorkbook(repository, 20);
      repository.updateWorkbookSettingsSections(repository.listWorkbooks()[0].id, { tts: { enabled: true, providerId: "azure-speech-ja" } });
    }, async ({ key }) => {
      await key(ENTER, /Page 1\//);
      await key("/profile", /profile/);
      assert.match(await key(ENTER, /No practice yet/), rows < 20 ? /Profile - Height[\s\S]*Esc back/ : /Profile - Height[\s\S]*Sun[\s\S]*goal met[\s\S]*Esc back/);
      await key(ESC, /Page 1\//);
      await key("/setting", /setting/);
      await key(ENTER, /Daily goal/);
      for (const section of [/Fields that every word/, /Organize tags/, /Default import file/, /Meaning questions/, /Tier colors/]) await key(RIGHT, section);
      let text = await key(RIGHT, /Text-to-speech/);
      assert.match(text, /Settings - Height/);
      await key(DOWN, /> Text-to-speech/);
      for (const row of ["Engine +‹ Azure Speech ›", "Status", "Region", "Voice", "Test voice", "Status", "Program", "Voice"]) {
        assert.match(await key(DOWN, new RegExp(`> ${row}`)), /Esc back to tabs|· Esc/);
      }
      assert.match(await key(ENTER, /Enter try again|Enter use/), /Settings - Height[\s\S]*Phonon voices[\s\S]*Esc back/);
      await key(ESC, /> Voice/);
      await key(DOWN, /> Test voice/);
      await key(ESC, /←→ tabs/);
      await key(ESC, /Page 1\//);
      await key("/tag", /tag/);
      await key(ENTER, /> +Type1 /);
      for (let index = 20; index > 0; index--) { await key("d", /Y delete/); await key("y", index === 1 ? /Add tag type/ : new RegExp(`Type${21 - index + 1}`)); }
      await key(ESC, /←→ tabs/);
      await key(ESC, /Unsaved settings changes/);
      text = await key(ENTER, /Confirm data removal/);
      assert.match(text, /Type yes:/);
      assert.match(text, /Enter confirm/);
      if (/more below/.test(text)) for (let index = 0; index < 20 && /more below/.test(text); index++) text = await key(DOWN, /↑↓ scroll/);
      assert.match(text, /Type20/);
    }));

    test(`import preview fits at ${rows} rows`, options, () => withTui(rows, (repository, directory) => {
      const file = join(directory, "words.txt");
      writeFileSync(file, Array.from({ length: 30 }, (_, index) => `Word: new${index}\nMeaning: value`).join("\n\n"));
      const workbook = japaneseWorkbook(repository);
      repository.setWorkbookImportFilePath(workbook.id, file);
    }, async ({ key }) => {
      await key(ENTER, /Page 1\//);
      await key("/import", /import/);
      let text = await key(ENTER, /All 30/);
      assert.match(text, /Import - Height/);
      assert.match(text, /new0/);
      assert.match(text, /Ctrl\+S import/);
      await key(DOWN, /1\/30/);
      text = await key(RIGHT, /↑ more above/);
      assert.match(text, /> \[x\] new/);
      await key(ENTER, /Enter\/Esc back/);
    }));

    test(`import text editor fits at ${rows} rows`, options, () => withTui(rows, (repository) => { japaneseWorkbook(repository); }, async ({ key }) => {
      await key(ENTER, /Page 1\//);
      await key("/import", /import/);
      assert.match(await key(ENTER, /No records yet/), /Import - Height[\s\S]*Ctrl\+P preview/);
      const text = await key(Array.from({ length: 30 }, (_, index) => `Word: new${index}\rMeaning: ${"value ".repeat(30)}`).join("\r\r"), /30 records: 30 new/);
      assert.match(text, /Meaning: value/);
      assert.match(await key("\x10", /All 30/), /Source +‹ Paste ›/);
    }));
  }
});
