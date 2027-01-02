import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository, type ImportEntryInput } from "../../src/data/db.js";
import { countChangedEntries, importFieldChanges, planImport } from "../../src/domain/import-plan.js";

function withWorkbook(run: (context: { repository: VocabularyRepository; workbook: ReturnType<VocabularyRepository["createConfiguredWorkbook"]>; noun: number; verb: number }) => void): void {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createConfiguredWorkbook({
      name: "Plan", vocabularyKind: "non_language", vocabularyLabel: "Word", vocabularyLanguageCode: null, presetAttributes: [],
      meaningAttributes: [{ position: 1, label: "English", languageCode: "EN" }, { position: 2, label: "Chinese", languageCode: "ZH" }],
      optionalAttributes: [{ key: "note", label: "Note", languageCode: null, required: false, visible: false, displayOrder: 1 }],
      tagTypes: [{ name: "Part of Speech", visible: true, tags: [{ name: "noun" }, { name: "verb" }] }],
    });
    const [noun, verb] = repository.listTagTypes(workbook.id)[0].tags.map((tag) => tag.id);
    run({ repository, workbook, noun, verb });
  } finally { repository.close(); }
}
const input = (vocabulary: string, meanings: string[], extra: Partial<ImportEntryInput> = {}): ImportEntryInput => ({ vocabulary, meanings, attributes: {}, tagIds: [], ...extra });

test("the plan reports every value and tag an update clears", () => withWorkbook(({ repository, workbook, noun, verb }) => {
  repository.addEntry(workbook.id, "run", "to run", ["to run", "跑"], { note: "irregular" }, [noun, verb]);
  const tagTypes = repository.listTagTypes(workbook.id);
  const [item] = planImport(workbook, repository.listEntries(workbook.id), [input("run", ["to move fast", ""], { tagIds: [verb] })]);
  assert.equal(item.status, "changed");
  assert.deepEqual(importFieldChanges(item, workbook, tagTypes), [
    { label: "English", kind: "value", before: "to run", after: "to move fast", cleared: [] },
    { label: "Chinese", kind: "value", before: "跑", after: "", cleared: ["跑"] },
    { label: "Note", kind: "value", before: "irregular", after: "", cleared: ["irregular"] },
    { label: "Part of Speech", kind: "tag", before: "noun, verb", after: "verb", cleared: ["noun"] },
  ]);
  const [bare] = planImport(workbook, repository.listEntries(workbook.id), [input("run", ["to run", "跑"], { attributes: { note: "irregular" } })]);
  assert.deepEqual(importFieldChanges(bare, workbook, tagTypes).map((change) => change.cleared), [["noun", "verb"]]);
}));

test("the save writes exactly what the plan shows, including repeated records", () => withWorkbook(({ repository, workbook, noun }) => {
  const old = repository.addEntry(workbook.id, "old", "before", ["before", ""]);
  repository.addEntry(workbook.id, "same", "same", ["same", ""]);
  const records = [
    input("old", ["first", ""]), input("old", ["second", "x"], { tagIds: [noun, noun] }),
    input("same", ["same", ""]), input("fresh", ["a", ""]), input("fresh", ["b", ""]), input("fresh", ["b", ""]),
  ];
  const plan = planImport(workbook, repository.listEntries(workbook.id), records);
  assert.deepEqual(plan.map((item) => item.status), ["changed", "changed", "unchanged", "new", "changed", "unchanged"]);
  assert.equal(plan[1].before!.meanings[0], "first");
  assert.equal(plan[3].target, plan[5].target);
  assert.equal(countChangedEntries(plan), 1);
  const result = repository.importEntries(workbook.id, records);
  assert.deepEqual([result.added, result.updated, result.unchanged], [1, 3, 2]);
  assert.deepEqual(result.entries.map((entry) => entry.vocabulary), ["old", "same", "fresh"]);
  for (const entry of result.entries) {
    const last = plan.filter((item) => item.after.vocabulary === entry.vocabulary).at(-1)!.after;
    assert.deepEqual({ meanings: entry.meanings, attributes: entry.attributes, tagIds: entry.tags.map((tag) => tag.id) }, { meanings: last.meanings, attributes: last.attributes, tagIds: last.tagIds });
  }
  assert.ok(Date.parse(repository.getEntry(old.id)!.updatedAt) > Date.parse(old.updatedAt));
}));

test("words match across Unicode forms without being rewritten", () => withWorkbook(({ repository, workbook }) => {
  const composed = "が"; const decomposed = "か\u3099";
  const entry = repository.addEntry(workbook.id, decomposed, "old", ["old", ""]);
  const result = repository.importEntries(workbook.id, [input(composed, ["new", ""]), input("ぎ", ["a", ""]), input("き\u3099", ["a", ""])]);
  assert.deepEqual([result.added, result.updated, result.unchanged], [1, 1, 1]);
  assert.equal(repository.getEntry(entry.id)!.vocabulary, decomposed);
  assert.equal(repository.getEntry(entry.id)!.meaning, "new");
  // Entries that already exist in both forms each keep their own match.
  const other = repository.addEntry(workbook.id, composed, "other", ["other", ""]);
  repository.importEntries(workbook.id, [input(composed, ["mine", ""])]);
  assert.deepEqual([entry.id, other.id].map((id) => repository.getEntry(id)!.meaning), ["new", "mine"]);
}));

test("words with one spelling are told apart by their readings", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const word = (reading: string, meaning: string, vocabulary = "十分") => input(vocabulary, [meaning], { attributes: reading ? { kana: reading } : {} });
    const ten = word("じゅっぷん", "ten minutes"); const enough = word("じゅうぶん", "enough");
    /** Imports into a workbook that has the saved words, and returns what the plan said and every word afterwards. */
    const run = (saved: ImportEntryInput[], records: ImportEntryInput[], leftOut: ImportEntryInput[] = []) => {
      const workbook = repository.createWorkbook(`Readings ${repository.listWorkbooks().length}`, "Word", "JP");
      for (const { vocabulary, meanings, attributes } of saved) repository.addEntry(workbook.id, vocabulary, meanings[0], meanings, attributes);
      const statuses = planImport(workbook, repository.listEntries(workbook.id), records, leftOut).map((item) => item.status);
      repository.importEntries(workbook.id, records, { leftOut });
      return [statuses, repository.listEntries(workbook.id).map((entry) => `${entry.attributes.kana} ${entry.meaning}`)];
    };
    const both = ["じゅっぷん ten minutes", "じゅうぶん enough"];
    assert.deepEqual(run([ten, enough], [ten, enough]), [["unchanged", "unchanged"], both]);
    assert.deepEqual(run([ten, enough], [word("ジュウブン", "plenty")]), [["changed"], ["じゅっぷん ten minutes", "ジュウブン plenty"]]);
    assert.deepEqual(run([], [ten, enough, enough]), [["new", "new", "unchanged"], both]);
    // The order does not matter, and neither does leaving out the record that is about the saved word.
    assert.deepEqual(run([ten], [enough, ten]), [["new", "unchanged"], both]);
    assert.deepEqual(run([ten], [enough], [ten]), [["new"], both]);
    // Alone, another reading still corrects the saved one, and a missing reading still matches.
    assert.deepEqual(run([word("からい", "painful", "辛い")], [word("つらい", "painful", "辛い")]), [["changed"], ["つらい painful"]]);
    assert.deepEqual(run([ten, enough], [word("じっぷん", "ten minutes"), enough]), [["changed", "unchanged"], ["じっぷん ten minutes", "じゅうぶん enough"]]);
    assert.deepEqual(run([word("", "ten minutes")], [ten]), [["changed"], ["じゅっぷん ten minutes"]]);
    assert.deepEqual(run([ten], [word("", "10 minutes")]), [["changed"], [" 10 minutes"]]);
    assert.deepEqual(run([word("あく / すく", "to be empty", "空く")], [word("すく", "to be empty", "空く")]), [["changed"], ["すく to be empty"]]);
  } finally { repository.close(); }
});
