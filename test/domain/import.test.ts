import assert from "node:assert/strict";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import test from "node:test";
import { TagType, WorkbookRow } from "../../src/data/db.js";
import { buildImportPreviewLines, cleanImportPath, formatImportDiagnostic, formatImportPreviewFilter, importFilePathsEqual, importPreviewPageSize, importPreviewWordCount, loadLabeledTextFile, paginateImportPreview, parseLabeledTextImport, shouldPromptToSaveImportPath } from "../../src/domain/import.js";

const workbook: WorkbookRow = {
  id: 1, name: "Japanese", wordCount: 0, createdAt: "2026-01-01",
  vocabularyLabel: "Japanese", vocabularyLanguageCode: "JP", vocabularyKind: "preset_language",
  importFilePath: null, listOrder: "add_asc", dailyGoal: null, todayPracticeCount: 0,
  meaningAttributes: [
    { id: 1, key: "meaning_1", position: 1, label: "English", languageCode: "EN" },
    { id: 2, key: "meaning_2", position: 2, label: "Chinese", languageCode: "ZH" },
    { id: 3, key: "meaning_3", position: 3, label: "日本語訳 (Simple JPN)", languageCode: "JP" },
  ],
  metadataAttributes: [
    { key: "vocab", role: "vocabulary", label: "Japanese", languageCode: "JP", required: true, visible: true, displayOrder: 0 },
    { id: 1, key: "meaning_1", role: "meaning", label: "English", languageCode: "EN", required: true, visible: true, displayOrder: 1 },
    { id: 2, key: "meaning_2", role: "meaning", label: "Chinese", languageCode: "ZH", required: false, visible: false, displayOrder: 2 },
    { id: 3, key: "meaning_3", role: "meaning", label: "日本語訳 (Simple JPN)", languageCode: "JP", required: false, visible: false, displayOrder: 3 },
    { id: 4, key: "kana", role: "optional", label: "読み方 (kana)", languageCode: "JP", required: false, visible: false, displayOrder: 4 },
    { id: 5, key: "example_sentence_1", role: "optional", label: "Example Sentence 1", languageCode: "JP", required: false, visible: false, displayOrder: 5 },
    { id: 6, key: "example_sentence_2", role: "optional", label: "Example Sentence 2", languageCode: "JP", required: false, visible: false, displayOrder: 6 },
  ],
};

const tagTypes: TagType[] = [{
  id: 1, workbookId: 1, name: "Part of Speech", position: 1, visible: true,
  tags: [{ id: 10, tagTypeId: 1, name: "名詞" }, { id: 11, tagTypeId: 1, name: "動詞" }],
}];

test("labeled text maps the supplied Japanese example by label regardless of order", () => {
  const preview = parseLabeledTextImport(`Japanese: 連休
読み方 (kana): れんきゅう
English: consecutive holidays / long weekend
Chinese: 连休，连续假期
日本語訳 (Simple JPN): 何日も続いて休みの日があること。
Part of Speech: 名詞
Example Sentence 1: 来週は連休です。 (Next week is a long weekend.)
Example Sentence 2: 連休に海へ行きます。 (I will go to the sea during the consecutive holidays.)`, workbook, tagTypes, []);

  assert.equal(preview.totalRecords, 1);
  assert.equal(preview.entries.length, 1);
  assert.deepEqual(preview.entries[0], {
    recordNumber: 1,
    vocabulary: "連休",
    meanings: ["consecutive holidays / long weekend", "连休，连续假期", "何日も続いて休みの日があること。"],
    attributes: {
      kana: "れんきゅう",
      example_sentence_1: "来週は連休です。 (Next week is a long weekend.)",
      example_sentence_2: "連休に海へ行きます。 (I will go to the sea during the consecutive holidays.)",
    },
    tagIds: [10],
  });
  assert.deepEqual(preview.diagnostics, []);
});

test("missing, empty, and whitespace meanings are valid while vocabulary is required", () => {
  const preview = parseLabeledTextImport("Japanese: first\n\nJapanese: second\nEnglish:\n\nJapanese: third\nEnglish:   \n\nEnglish: definition", workbook, tagTypes, []);
  assert.deepEqual(preview.entries.map((entry) => entry.meanings), [["", "", ""], ["", "", ""], ["", "", ""]]);
  assert.equal(preview.skippedInvalid, 1);
  assert.match(preview.diagnostics.map((item) => item.message).join("\n"), /missing required field "Japanese"/);
});

test("records report every row with status, vocabulary, and compact ignored-data counts", () => {
  const preview = parseLabeledTextImport(`\uFEFFJapanese: 猫\r
English: cat: a small feline\r
Unused: value\r
Part of Speech: 名詞, unknown\r
\r
Japanese: 犬\r
English: dog\r
\r
Japanese: 犬\r
English: duplicate\r
\r
Japanese: 鳥\r
bad line\r
English: bird\r
\r
Japanese: 魚`, workbook, tagTypes, ["猫"]);

  assert.deepEqual(preview.entries.map((entry) => entry.vocabulary), ["猫", "犬", "犬", "魚"]);
  assert.equal(preview.skippedDuplicates, 2);
  assert.equal(preview.skippedInvalid, 1);
  assert.deepEqual(preview.records.map((record) => [record.status, record.vocabulary]), [
    ["duplicate", "猫"], ["ready", "犬"], ["duplicate", "犬"], ["invalid", "鳥"], ["ready", "魚"],
  ]);
  assert.match(buildImportPreviewLines(preview).join("\n"), /\+1 ignored field, \+1 ignored tag/);
  assert.doesNotMatch(buildImportPreviewLines(preview).join("\n"), /Record 1:/);
  assert.equal(formatImportPreviewFilter("All", true), " All ");
  assert.equal(formatImportPreviewFilter("Ready", false), "Ready");
  assert.equal(importPreviewWordCount(preview, "records"), "5 words");
  assert.equal(importPreviewWordCount(preview, "ready"), "2 words");
  assert.equal(importPreviewWordCount(preview, "duplicates"), "2 words");
  assert.equal(importPreviewWordCount(preview, "invalid"), "1 word");
  assert.deepEqual(paginateImportPreview(preview, "duplicates", 1, 1).records.map((record) => record.vocabulary), ["犬"]);
  assert.equal(paginateImportPreview(preview, "ready", 99, 10).pageIndex, 0);
});

const messages = (preview: ReturnType<typeof parseLabeledTextImport>) => preview.diagnostics.map(formatImportDiagnostic);

test("labels and tags ignore case only when one name matches, and repeated fields are invalid", () => {
  const field = (label: string) => ({ ...workbook, meaningAttributes: [{ ...workbook.meaningAttributes[0], label }] });
  const ambiguous = parseLabeledTextImport("Japanese: value", field("Japanese"), tagTypes, []);
  assert.equal(ambiguous.entries.length, 0);
  assert.match(messages(ambiguous)[0], /^Line 1: "Japanese" matches more than one field$/);

  const exactWins = parseLabeledTextImport("Japanese: 猫\njapanese: cat", field("japanese"), tagTypes, []);
  assert.deepEqual([exactWins.entries[0].vocabulary, exactWins.entries[0].meanings], ["猫", ["cat"]]);
  assert.match(messages(parseLabeledTextImport("JAPANESE: 猫", field("japanese"), tagTypes, []))[0], /matches more than one field/);

  const folded = parseLabeledTextImport("japanese: 猫\nENGLISH: cat", workbook, tagTypes, []);
  assert.deepEqual([folded.entries[0].vocabulary, folded.entries[0].meanings[0]], ["猫", "cat"]);

  const repeated = parseLabeledTextImport("Japanese: 猫\njapanese: 犬\nEnglish: cat", workbook, tagTypes, []);
  assert.equal(repeated.entries.length, 0);
  assert.deepEqual(messages(repeated), [`Line 2: field "Japanese" appears more than once`]);

  const englishTags: TagType[] = [{ ...tagTypes[0], tags: [{ id: 1, tagTypeId: 1, name: "Noun" }, { id: 2, tagTypeId: 1, name: "VERB" }, { id: 3, tagTypeId: 1, name: "verb" }] }];
  const tags = parseLabeledTextImport("Japanese: 猫\nPart of speech: noun, verb, Verb", workbook, englishTags, []);
  assert.deepEqual(tags.entries[0].tagIds, [1, 3]);
  assert.deepEqual(messages(tags), [`Line 2: "Verb" matches more than one Part of Speech tag`]);
});

test("Japanese colons and commas separate fields and tags", () => {
  const preview = parseLabeledTextImport("Japanese：走る\nEnglish：run: move fast\nPart of Speech：名詞、動詞\n\nJapanese: 時刻：分", workbook, tagTypes, []);
  assert.deepEqual(preview.diagnostics, []);
  assert.deepEqual(preview.entries.map(({ vocabulary, meanings, tagIds }) => [vocabulary, meanings[0], tagIds]), [["走る", "run: move fast", [10, 11]], ["時刻：分", "", []]]);

  const named: TagType[] = [{ ...tagTypes[0], name: "種類：主", tags: [{ id: 1, tagTypeId: 1, name: "名、動" }, { id: 2, tagTypeId: 1, name: "動" }] }];
  const punctuated = parseLabeledTextImport("Japanese: 走る\n種類：主: 名、動, 動", workbook, named, []);
  assert.deepEqual(punctuated.diagnostics, []);
  assert.deepEqual(punctuated.entries[0].tagIds, [1, 2]);
});

test("problems give the line in the file and the closest name", () => {
  const preview = parseLabeledTextImport("\r\nJapanese: 猫\r\nEnglsh: cat\r\n \t\r\n\r\nJapanese: 犬\r\nbad line\r\n\r\nEnglish: bird\r\nCompletely other: x", workbook, tagTypes, []);
  assert.deepEqual(messages(preview), [
    `Line 3: unknown field "Englsh". Did you mean "English"?`,
    `Line 7: no ":" after a field name in "bad line"`,
    `Line 10: unknown field "Completely other"`,
    `Line 9: missing required field "Japanese"`,
  ]);
  // One of two characters differs, which is too much to suggest.
  assert.deepEqual(messages(parseLabeledTextImport("Japanese: 猫\nPart of Speech: 名司", workbook, tagTypes, [])), [`Line 2: unknown Part of Speech tag "名司"`]);
});

test("copied paths may be wrapped in quotes", () => {
  assert.equal(cleanImportPath(` "C:\\My words\\list.txt" `), "C:\\My words\\list.txt");
  assert.equal(cleanImportPath("'words.txt'"), "words.txt");
  assert.equal(cleanImportPath(`"words.txt`), `"words.txt`);
});

test("the file loader accepts UTF-8 txt files and rejects other extensions and invalid UTF-8", async () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-import-"));
  try {
    const valid = join(directory, "words.txt");
    writeFileSync(valid, Buffer.from("\uFEFFJapanese: 猫", "utf8"));
    assert.equal((await loadLabeledTextFile(valid)).text, "Japanese: 猫");
    assert.equal((await loadLabeledTextFile(`"${valid}"`)).path, valid);
    await assert.rejects(() => loadLabeledTextFile(join(directory, "words.csv")), /\.txt files only/);
    await assert.rejects(() => loadLabeledTextFile(join(directory, "missing.txt")), /ENOENT/);
    const invalid = join(directory, "invalid.txt");
    writeFileSync(invalid, Buffer.from([0xc3, 0x28]));
    await assert.rejects(() => loadLabeledTextFile(invalid), /valid UTF-8/);
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
});

test("empty files produce an empty, non-importable preview", () => {
  const preview = parseLabeledTextImport(" \r\n\r\n ", workbook, tagTypes, []);
  assert.equal(preview.totalRecords, 0);
  assert.deepEqual(preview.entries, []);
  assert.equal(importPreviewWordCount(preview, "records"), "0 words");
});

test("import preview page sizing stays below the terminal repaint boundary", () => {
  assert.equal(importPreviewPageSize(24, false), 8);
  assert.equal(importPreviewPageSize(24, true), 7);
  assert.equal(importPreviewPageSize(10, false), 1);
});

test("import file path comparison resolves equivalent paths", () => {
  assert.equal(importFilePathsEqual("words.txt", resolve("words.txt")), true);
  assert.equal(importFilePathsEqual("words.txt", null), false);
  assert.equal(shouldPromptToSaveImportPath("words.txt", resolve("words.txt")), false);
  assert.equal(shouldPromptToSaveImportPath("alternate.txt", resolve("words.txt")), true);
  if (process.platform === "win32") assert.equal(importFilePathsEqual("C:\\IMPORTS\\WORDS.TXT", "c:\\imports\\words.txt"), true);
});
