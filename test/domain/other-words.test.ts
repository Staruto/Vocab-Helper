import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository, type MetadataAttribute } from "../../src/data/db.js";
import { createPresetAttributes } from "../../src/domain/attributes.js";
import { filterEntriesForSearch } from "../../src/domain/search.js";

const field = (key: string, label: string, role: "meaning" | "optional", displayOrder: number, visible = true): MetadataAttribute => ({ key, label, role, displayOrder, visible, languageCode: null, required: false });

/** N4 and N5 name and order their fields differently, and each has one that the other lacks. */
function seed() {
  const repository = new VocabularyRepository(":memory:");
  const create = (name: string, fields: MetadataAttribute[], code: string | null = "JP") => repository.createConfiguredWorkbook({
    name, vocabularyKind: code ? "preset_language" : "non_language", vocabularyLabel: "Word", vocabularyLanguageCode: code, presetAttributes: createPresetAttributes(code),
    meaningAttributes: fields.filter(({ role }) => role === "meaning").map(({ label, visible, displayOrder }) => ({ position: displayOrder, label, languageCode: null, visible })),
    optionalAttributes: fields.filter(({ role }) => role === "optional"),
    tagTypes: [{ name: "Part of Speech", visible: true, tags: [{ name: "名詞" }] }],
  });
  const n4 = create("N4", [field("meaning_1", "English", "meaning", 1), field("meaning_2", "Chinese", "meaning", 2), field("memo", "Memo", "optional", 1), field("only4", "Only N4", "optional", 2)]);
  const n5 = create("N5", [field("meaning_1", "Meaning", "meaning", 1), field("meaning_2", "Japanese", "meaning", 2), field("meaning_3", "chinese ", "meaning", 3), field("note", "memo", "optional", 1), field("only5", "Only N5", "optional", 2)]);
  return { repository, n4, n5, create };
}

test("words of other workbooks of the same language come with their values in the fields of the open one", () => {
  const { repository, n4, n5, create } = seed();
  try {
    create("N3", [field("meaning_1", "English", "meaning", 1)]); // Has no words.
    const topic = create("Topic", [field("meaning_1", "English", "meaning", 1)], null);
    repository.addEntry(topic.id, "図書館", "library");
    repository.addEntry(n4.id, "駅前", "in front of the station");
    const noun = repository.listTagTypes(n5.id)[0].tags[0];
    const library = repository.addEntry(n5.id, "図書館", "library", ["library", "本がある所", "图书馆"], { note: "quiet", only5: "hidden" }, [noun.id]);
    const station = repository.addEntry(n5.id, "駅", "station");

    assert.deepEqual(repository.listOtherWorkbooks(n4.id).map(({ name }) => name), ["N5"]);
    assert.deepEqual(repository.listOtherWorkbooks(topic.id), []);
    assert.deepEqual(repository.listOtherWords(topic.id), { entries: [], tagTypes: [] });
    const words = repository.listOtherWords(n4.id);
    assert.deepEqual(words.entries.map(({ id, workbookId }) => [id, workbookId]), [[library.id, n5.id], [station.id, n5.id]]);
    assert.deepEqual(words.entries[0].meanings, ["library", "图书馆"]);
    assert.equal(words.entries[0].attributes.memo, "quiet");
    assert.deepEqual(Object.values(words.entries[0].attributes).filter(Boolean), ["quiet"]); // A field that only N5 has is left out.
    assert.deepEqual(repository.listOtherWords(n5.id).entries.map(({ vocabulary, meanings }) => [vocabulary, meanings]), [["駅前", ["in front of the station", "", ""]]]);

    const find = (query: string) => filterEntriesForSearch(words.entries, n4, words.tagTypes, query).map(({ vocabulary }) => vocabulary);
    assert.deepEqual([find("图书"), find("QUIET"), find("名詞"), find("駅"), find("本が"), find("hidden")], [["図書館"], ["図書館"], ["図書館"], ["駅"], [], []]);

    repository.setWorkbookListOrder(n4.id, "add_desc");
    assert.deepEqual(repository.listOtherWords(n4.id).entries.map(({ id }) => id), [station.id, library.id]); // The order of the open list.
    assert.deepEqual(repository.listEntries(n5.id)[0], repository.getEntry(library.id));
  } finally { repository.close(); }
});

test("an inactive preset field of another workbook has no value", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const n4 = repository.createWorkbook("N4", "Word", "JP");
    const n5 = repository.createWorkbook("N5", "Word", "JP");
    repository.addEntry(n5.id, "図書館", "library", undefined, { kana: "としょかん" });
    assert.equal(repository.listOtherWords(n4.id).entries[0].attributes.kana, "としょかん");
    repository.updateWorkbookSettingsSections(n5.id, { attributes: { vocabularyLabel: "Word", fields: n5.metadataAttributes.filter(({ role }) => role !== "vocabulary").map((item) => item.key === "kana" ? { ...item, active: false } : item) } });
    assert.equal(repository.listOtherWords(n4.id).entries[0].attributes.kana, "");
  } finally { repository.close(); }
});
