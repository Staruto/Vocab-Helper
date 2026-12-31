import assert from "node:assert/strict";
import test from "node:test";
import { parseSimilarWords } from "../../src/domain/similar-words.js";
import { VocabularyRepository } from "../../src/data/db.js";
import { parseLabeledTextImport } from "../../src/domain/import.js";
import { createAddDetailEditor, createDetailEditor, saveDetailEditor, updateDetailEditor } from "../../src/state/detail-editor.js";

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

test("add, edit, and labeled imports preserve the source", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    let workbook = repository.createWorkbook("English", "Word", "EN");
    workbook = repository.updateWorkbookAttributes(workbook.id, {
      vocabularyLabel: workbook.vocabularyLabel,
      fields: workbook.metadataAttributes.filter((field) => field.role !== "vocabulary").map((field) => field.presetKey ? { ...field, active: field.presetKey === "similar_words", label: field.presetKey === "similar_words" ? "Related" : field.label } : field),
    });
    const value = "{near} (short distance), {close}";
    const context = { workbook, tagTypes: [] };
    let state = updateDetailEditor(createAddDetailEditor(context), { type: "change", text: `Word: nearby\nPrimary Meaning: not far\nRelated: ${value}`, cursor: 0 }, context);
    state = updateDetailEditor(state, { type: "exit" }, context);
    state = saveDetailEditor(state, context, (draft) => repository.addEntry(workbook.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds));
    assert.ok(state.original);
    const entry = state.original;
    assert.equal(entry.attributes.similar_words, value);
    let editor = createDetailEditor(entry, context, true);
    assert.equal(editor.text, `Word: nearby\nPrimary Meaning: not far\nRelated: ${value}`);
    editor = updateDetailEditor(editor, { type: "change", text: `${editor.text} {next}`, cursor: 0 }, context);
    editor = updateDetailEditor(editor, { type: "exit" }, context);
    editor = saveDetailEditor(editor, context, (draft, options) => repository.updateEntry(entry.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds, options));
    assert.equal(editor.mode, "view");
    assert.equal(editor.original?.attributes.similar_words, `${value} {next}`);
    const preview = parseLabeledTextImport(`Word: nearby\nPrimary Meaning: not far\nRelated: ${value}`, workbook, []);
    assert.deepEqual(preview.issues, []);
    assert.equal(preview.entries[0].attributes.similar_words, value);
    assert.equal(repository.importEntries(workbook.id, preview.entries).updated, 1);
    assert.equal(repository.getEntry(entry.id)?.attributes.similar_words, value);
    const newPreview = parseLabeledTextImport(`Word: adjacent\nPrimary Meaning: next to\nRelated: ${value}`, workbook, []);
    const imported = repository.importEntries(workbook.id, newPreview.entries);
    assert.equal(imported.added, 1);
    assert.equal(imported.entries[0].attributes.similar_words, value);
  } finally { repository.close(); }
});

test("items can be separated by any usual separator", () => {
  const items = [{ word: "delay", explanation: "often a problem; late" }, { word: "defer" }, { word: "put off" }];
  for (const separator of [" ", ", ", "; ", " / ", "/", "、", "；", "，", "／"]) {
    assert.deepEqual(parseSimilarWords(["{delay}(often a problem; late)", "{defer}", "{put off}"].join(separator)), items, separator);
  }
  for (const text of ["{near};", "{near};; {close}", "; {near}"]) assert.equal(parseSimilarWords(text), null, text);
});
