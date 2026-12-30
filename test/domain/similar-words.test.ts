import assert from "node:assert/strict";
import test from "node:test";
import { parseSimilarWords, similarWordLines } from "../../src/domain/similar-words.js";
import { VocabularyRepository } from "../../src/data/db.js";
import { buildDetailSections } from "../../src/ui/display/detail-display.js";
import { parseLabeledTextImport } from "../../src/domain/import.js";
import { createAddDetailEditor, createDetailEditor, detailEditRows, saveDetailEditor, updateDetailEditor } from "../../src/state/detail-editor.js";

test("similar words support optional explanations, separators, and punctuation within items", () => {
  assert.deepEqual(parseSimilarWords(" { near by } ( short distance, usually (physical) ) , {close} {隣} () "), [
    { word: "near by", explanation: "short distance, usually (physical)" },
    { word: "close" }, { word: "隣" },
  ]);
  assert.deepEqual(parseSimilarWords("{a,b}(one),{c} (two) {d}"), [
    { word: "a,b", explanation: "one" }, { word: "c", explanation: "two" }, { word: "d" },
  ]);
});

test("malformed and mixed values fall back as a whole", () => {
  for (const value of ["", "near, close", "{}", "{ } (why)", "{near", "{{near}}", "{near} (unclosed", "{near} (extra))", "{near} trailing", "prefix {near}", "{near}{close}", "{near},", "{near},, {close}"]) {
    assert.equal(parseSimilarWords(value), null, value);
  }
});

test("similar word lines retain styling boundaries and start each item on a new line", () => {
  const items = [{ word: "near", explanation: "short distance" }, { word: "close" }];
  assert.deepEqual(similarWordLines(items, 80, (text) => text.length), [
    [{ text: "near", highlight: true }, { text: "  short distance", highlight: false }],
    [{ text: "close", highlight: true }],
  ]);
  const lines = similarWordLines(items, 3, (text) => text.length);
  assert.deepEqual(lines.slice(0, 2), [
    [{ text: "nea", highlight: true }],
    [{ text: "r", highlight: true }, { text: "  ", highlight: false }],
  ]);
  assert.equal(lines.flat().map((span) => span.text).join(""), "near  short distanceclose");
  assert.ok(lines.every((line) => line.reduce((sum, span) => sum + span.text.length, 0) <= 3));
  const wideLines = similarWordLines([{ word: "隣近", explanation: "近い" }], 4, (text) => Array.from(text).reduce((sum, char) => sum + (char.charCodeAt(0) > 255 ? 2 : 1), 0));
  assert.deepEqual(wideLines, [[{ text: "隣近", highlight: true }], [{ text: "  近", highlight: false }], [{ text: "い", highlight: false }]]);
});

test("only the active preset identity receives structured details", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createWorkbook("English", "Word", "EN");
    const value = "{near} (short distance) {close}";
    const entry = repository.addEntry(workbook.id, "nearby", "not far", ["not far"], { similar_words: value });
    const preset = workbook.metadataAttributes.find((field) => field.presetKey === "similar_words")!;
    const renamed = { ...preset, key: "similar_words_2", label: "Related words" };
    const fields = [renamed, { ...preset, presetKey: null, key: "custom", label: "Similar Words" }];
    const customEntry = { ...entry, attributes: { similar_words_2: value, custom: value } };
    assert.deepEqual(buildDetailSections({ ...workbook, metadataAttributes: fields }, customEntry, []).attributes, [
      { key: "Related words", value, similarWords: [{ word: "near", explanation: "short distance" }, { word: "close" }] },
      { key: "Similar Words", value },
    ]);
    assert.deepEqual(buildDetailSections({ ...workbook, metadataAttributes: [{ ...renamed, active: false }] }, customEntry, []).attributes, []);
    for (const raw of ["legacy text", "{near} (why) trailing", ""]) {
      const field = buildDetailSections({ ...workbook, metadataAttributes: [preset] }, { ...entry, attributes: { similar_words: raw } }, []).attributes[0];
      assert.deepEqual(field, { key: "Similar Words", value: raw || "—" });
    }
  } finally { repository.close(); }
});

test("add, edit, and labeled imports preserve the source and share formatted details", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    let workbook = repository.createWorkbook("English", "Word", "EN");
    workbook = repository.updateWorkbookAttributes(workbook.id, {
      vocabularyLabel: workbook.vocabularyLabel,
      fields: workbook.metadataAttributes.filter((field) => field.role !== "vocabulary").map((field) => field.presetKey ? { ...field, active: field.presetKey === "similar_words", label: field.presetKey === "similar_words" ? "Related" : field.label } : field),
    });
    const value = "{near} (short distance), {close}";
    let state = createAddDetailEditor(workbook);
    for (const input of ["nearby", "not far", value]) {
      state = updateDetailEditor(state, { type: "change", value: input }, workbook, []);
      state = updateDetailEditor(state, { type: "move", delta: 1 }, workbook, []);
    }
    state = updateDetailEditor(state, { type: "exit" }, workbook, []);
    state = saveDetailEditor(state, workbook, (draft) => repository.addEntry(workbook.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds));
    assert.ok(state.original);
    const entry = state.original;
    assert.equal(entry.attributes.similar_words, value);
    const expected = buildDetailSections(workbook, entry, []).attributes;
    let editor = createDetailEditor(entry, true);
    assert.equal(editor.draft.attributes.similar_words, value);
    const rowIndex = detailEditRows(workbook, []).findIndex((row) => row.kind === "attribute" && row.key === "similar_words");
    editor = updateDetailEditor(editor, { type: "move", delta: rowIndex }, workbook, []);
    editor = updateDetailEditor(editor, { type: "change", value: `${value} ` }, workbook, []);
    editor = updateDetailEditor(editor, { type: "exit" }, workbook, []);
    editor = saveDetailEditor(editor, workbook, (draft, options) => repository.updateEntry(entry.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds, options));
    assert.equal(editor.mode, "view");
    const edited = editor.original;
    assert.ok(edited);
    assert.deepEqual(buildDetailSections(workbook, edited, []).attributes, expected);
    const preview = parseLabeledTextImport(`Word: nearby\nPrimary Meaning: not far\nRelated: ${value}`, workbook, []);
    assert.deepEqual(preview.issues, []);
    assert.equal(preview.entries[0].attributes.similar_words, value);
    assert.equal(repository.importEntries(workbook.id, preview.entries).unchanged, 1);
    assert.deepEqual(buildDetailSections(workbook, repository.getEntry(entry.id)!, []).attributes, expected);
    const newPreview = parseLabeledTextImport(`Word: adjacent\nPrimary Meaning: next to\nRelated: ${value}`, workbook, []);
    const imported = repository.importEntries(workbook.id, newPreview.entries);
    assert.equal(imported.added, 1);
    assert.deepEqual(buildDetailSections(workbook, imported.entries[0], []).attributes, expected);
  } finally { repository.close(); }
});

test("items can be separated by any usual separator", () => {
  const items = [{ word: "delay", explanation: "often a problem; late" }, { word: "defer" }, { word: "put off" }];
  for (const separator of [" ", ", ", "; ", " / ", "/", "、", "；", "，", "／"]) {
    assert.deepEqual(parseSimilarWords(["{delay}(often a problem; late)", "{defer}", "{put off}"].join(separator)), items, separator);
  }
  for (const text of ["{near};", "{near};; {close}", "; {near}"]) assert.equal(parseSimilarWords(text), null, text);
});
