import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { copiedSetup, defaultSetup, hasLanguage, setupConfiguration, WORKBOOK_LANGUAGES } from "../../src/domain/workbook-setup.js";
import { activeLabels, setupSummary, tagsText } from "../../src/ui/display/new-workbook-display.js";

const language = (name: string) => WORKBOOK_LANGUAGES.find((candidate) => candidate.name === name)!;

test("a name is all that the usual setup of every language needs", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    for (const candidate of WORKBOOK_LANGUAGES) {
      const workbook = repository.createConfiguredWorkbook(setupConfiguration(`My ${candidate.name}`, candidate, defaultSetup(candidate)));
      assert.ok(hasLanguage(workbook, candidate));
      assert.equal(workbook.meaningAttributes.length, 1);
      assert.equal(workbook.meaningAttributes[0].visible, true);
      assert.equal(repository.listTagTypes(workbook.id).length, candidate.kind === "non_language" ? 0 : 1);
    }
    const [japanese] = repository.listWorkbooks().filter((workbook) => workbook.vocabularyLanguageCode === "JP");
    assert.equal(japanese.vocabularyLabel, "Japanese");
    assert.deepEqual(japanese.metadataAttributes.filter(({ visible }) => visible).map(({ presetKey, label }) => presetKey ?? label), ["Japanese", "English", "kana"]);
  } finally { repository.close(); }
});

test("the meanings of English words are not called English", () => {
  const meaning = (name: string) => defaultSetup(language(name)).attributes.fields[0];
  assert.deepEqual([meaning("Korean").label, meaning("Korean").languageCode], ["English", "EN"]);
  assert.deepEqual([meaning("English").label, meaning("English").languageCode], ["Meaning", null]);
  assert.deepEqual([meaning("Not a language").label, meaning("Not a language").languageCode], ["Meaning", null]);
});

test("a copied setup has everything of the first workbook, but shares nothing with it", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const japanese = language("Japanese");
    const setup = defaultSetup(japanese);
    const fields = [
      ...setup.attributes.fields.map((field) => field.presetKey === "verb_pair" ? { ...field, active: false } : field),
      { key: "meaning_2", role: "meaning" as const, label: "Chinese", languageCode: "ZH", required: false, visible: false, displayOrder: 2 },
      { key: "note", role: "optional" as const, label: "Note", languageCode: null, required: false, visible: false, displayOrder: 1 },
    ];
    const first = repository.createConfiguredWorkbook(setupConfiguration("N4", japanese, {
      attributes: { vocabularyLabel: "言葉", fields }, tagTypes: [{ name: "Level", visible: false, tags: [{ name: "N4" }, { name: "N3" }] }], goal: "",
    }), { dailyGoal: 30 });

    repository.updateWorkbookSettingsSections(first.id, { test: { mode: "review", types: ["sentence"], words: 20 } });
    const copy = copiedSetup(first, repository.listTagTypes(first.id));
    assert.equal(copy.goal, "30");
    assert.doesNotMatch(JSON.stringify(copy), /"(id|attributeId|workbookId|tagTypeId)"/);
    const second = repository.createConfiguredWorkbook(setupConfiguration("N3", japanese, copy), { dailyGoal: 30, copyFrom: first.id });
    const fieldsOf = (workbook: typeof first) => workbook.metadataAttributes.map(({ id: _id, ...field }) => field);
    const tagsOf = (workbook: typeof first) => repository.listTagTypes(workbook.id).map(({ name, visible, tags }) => [name, visible, tags.map((tag) => tag.name)]);
    assert.deepEqual(fieldsOf(second), fieldsOf(first));
    assert.deepEqual(tagsOf(second), tagsOf(first));
    assert.deepEqual(second.testSettings, { mode: "review", types: ["sentence"], words: 20 });

    // Changing the new workbook leaves the first one alone.
    repository.updateWorkbookSettingsSections(second.id, { name: "N3 words", tags: { types: [] } }, true);
    assert.equal(repository.getWorkbook(second.id)?.name, "N3 words");
    assert.deepEqual(tagsOf(first), [["Level", false, ["N3", "N4"]]]);
    assert.equal(repository.getWorkbook(first.id)?.name, "N4");
  } finally { repository.close(); }
});

test("the summaries of a setup count what it has", () => {
  const setup = defaultSetup(language("Japanese"));
  assert.deepEqual(activeLabels(setup, "optional"), ["読み方 (kana)", "Example Sentence 1-5", "Common Collocations", "Similar Words", "Verb Pair"]);
  assert.match(setupSummary({ ...setup, goal: "30" }), /^1 meaning, \d+ tags, 30 a day$/);
  assert.match(tagsText(setup), /^Part of Speech, \d+ tags$/);
  const topic = defaultSetup(language("Not a language"));
  assert.equal(setupSummary(topic), "1 meaning, no tags");
  assert.equal(tagsText(topic), "None");
  assert.equal(tagsText({ ...topic, tagTypes: [{ name: "A", visible: true, tags: [] }, { name: "B", visible: true, tags: [{ name: "x" }] }] }), "2 types, 1 tag");
});
