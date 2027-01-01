import assert from "node:assert/strict";
import test from "node:test";
import type { TagType, WorkbookRow } from "../../src/data/db.js";
import { addMissingFields, compareEntryText, exportEntryText, fieldNameLength, formatEntryText, pasteEntryText, readEntryText, setEntryTextTags, tagTypeAt } from "../../src/domain/entry-text.js";
import { parseLabeledTextImport } from "../../src/domain/import.js";

const field = (key: string, label: string) => ({ key, label, role: "optional" as const, languageCode: null, required: false, visible: false, displayOrder: 1 });
const workbook = {
  vocabularyLabel: "日本語", meaningAttributes: [{ position: 1, label: "English", languageCode: null }],
  metadataAttributes: [field("kana", "読み方 (kana)"), field("one", "Example 1"), field("two", "Example 2")],
} as unknown as WorkbookRow;
const tagTypes: TagType[] = [{ id: 1, workbookId: 1, name: "Type", position: 1, visible: true, tags: [{ id: 1, tagTypeId: 1, name: "動詞 (自動詞)" }, { id: 2, tagTypeId: 1, name: "a, b、c" }, { id: 3, tagTypeId: 1, name: "a" }] }];
const context = { workbook, tagTypes };
const blank = "日本語: \nEnglish: \n読み方 (kana): \nExample 1: \nExample 2: \nType: ";
const saved = "日本語: 閉める\nEnglish: to close\n読み方 (kana): しめる\nExample 1: 窓を閉める\nExample 2: 店を閉める\nType: 動詞 (自動詞)";
const at = (text: string, cursor = text.length) => ({ text, cursor });
const paste = (text: string, pasted: string) => pasteEntryText(text, pasted, context)?.text ?? null;

test("a pasted word replaces the text, so the field names on the page are never in its way", () => {
  const record = "日本語: 届く\n読み方 (kana): とどく\nEnglish: to arrive";
  for (const text of [blank, saved, ""]) assert.equal(paste(text, `\n${record}\n\n`), record);
  assert.equal(paste(blank, "Japanese: 届く\nEnglish: to arrive\nExample 1: x"), "Japanese: 届く\nEnglish: to arrive\nExample 1: x"); // From another workbook: shown whole, with its unknown field reported.
  const { cleared, changed, lines } = compareEntryText(readEntryText(saved, context), readEntryText(record, context), context);
  assert.deepEqual([changed, cleared, [...lines]], [["日本語", "English", "読み方 (kana)"], ["Example 1", "Example 2", "Type"], [1, 2, 3]]);
});

test("pasted fields go to their own lines, and other text to the caret", () => {
  assert.equal(paste(saved, "Example 2: 目を閉める\nExample 1: ドアを閉める"), saved.replace("窓を閉める", "ドアを閉める").replace("店を閉める", "目を閉める"));
  assert.equal(paste("日本語: 閉める", "English: to close\nExample 1: x"), "日本語: 閉める\nEnglish: to close\nExample 1: x");
  assert.equal(paste(blank, "日本語：届く"), blank.replace("日本語: ", "日本語: 届く"));
  assert.equal(paste(blank, "Example 1: x"), blank.replace("Example 1: ", "Example 1: x"));
  assert.deepEqual(pasteEntryText(saved, "English: to shut", context), at(saved.replace("to close", "to shut"), "日本語: 閉める\nEnglish: to shut".length));
  for (const text of ["閉める", "no field: here", "first line\nsecond line", "English: a\nsecond line", "\n", ""]) assert.equal(paste(blank, text), null, text);
});

test("a word survives the way to text and back, also with commas in tags and fields that share a name", () => {
  const shared = { workbook: { ...workbook, vocabularyLabel: "English" }, tagTypes };
  const entry = { vocabulary: "close", meanings: ["shut"], attributes: { kana: "", one: "a: b", two: "Type: x" }, tags: [tagTypes[0].tags[1], tagTypes[0].tags[2]] } as unknown as Parameters<typeof formatEntryText>[0];
  const text = formatEntryText(entry, shared);
  assert.equal(text, "English: close\nEnglish: shut\n読み方 (kana): \nExample 1: a: b\nExample 2: Type: x\nType: a, b、c, a");
  const { issues, fields: _, ...content } = readEntryText(text, shared);
  assert.deepEqual(issues, []);
  assert.deepEqual(content, { vocabulary: "close", meanings: ["shut"], attributes: { kana: "", one: "a: b", two: "Type: x" }, tagIds: [2, 3] });
  assert.deepEqual(parseLabeledTextImport("日本語: x\nType: a、 a, b、c", workbook, tagTypes).entries[0].tagIds, [3, 2]);
});

test("an exported word leaves out empty fields, unless their order tells fields with one name apart", () => {
  const entry = { vocabulary: "閉める", meanings: ["to close"], attributes: { kana: " ", one: "窓を\n閉める" }, tags: [] } as unknown as Parameters<typeof exportEntryText>[0];
  const text = exportEntryText(entry, context);
  assert.equal(text, "日本語: 閉める\nEnglish: to close\nExample 1: 窓を 閉める");
  const imported = parseLabeledTextImport(text, workbook, tagTypes);
  assert.deepEqual([imported.issues, imported.entries], [[], [{ vocabulary: "閉める", meanings: ["to close"], attributes: { one: "窓を 閉める" }, tagIds: [] }]]);

  const shared = { workbook: { ...workbook, metadataAttributes: [field("one", "Example"), field("two", "Example")] } as WorkbookRow, tagTypes };
  const second = exportEntryText({ ...entry, attributes: { two: "店を閉める" } }, shared);
  assert.equal(second, "日本語: 閉める\nEnglish: to close\nExample: \nExample: 店を閉める");
  assert.equal(readEntryText(second, shared).attributes.two, "店を閉める");
});

test("fields can be added, tags written, and names measured", () => {
  assert.deepEqual(addMissingFields(at("日本語: 届く\nType: a\n"), context), at("日本語: 届く\nType: a\nEnglish: \n読み方 (kana): \nExample 1: \nExample 2: ", "日本語: 届く\nType: a\nEnglish: ".length));
  assert.equal(addMissingFields(at(""), context).text, blank);
  assert.deepEqual(addMissingFields(at(saved, 3), context), at(saved, 3));
  assert.deepEqual(setEntryTextTags(blank, tagTypes[0], [3, 1], context), at(`${blank}動詞 (自動詞), a`));
  assert.equal(tagTypeAt(at(saved), context)?.id, 1);
  assert.equal(tagTypeAt(at(saved, 0), context), null);
  assert.deepEqual(["読み方 (kana): x", " english ： x", "Other: x", "no colon", ""].map((line) => fieldNameLength(line, context)), [11, 10, 0, 0, 0]);
});
