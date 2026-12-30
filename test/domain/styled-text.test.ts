import assert from "node:assert/strict";
import test from "node:test";
import { exampleSentence, highlightWord, parseExampleSentence, wrapStyledText } from "../../src/domain/styled-text.js";
import { VocabularyRepository } from "../../src/data/db.js";
import { buildDetailSections } from "../../src/ui/display/detail-display.js";
import { parseLabeledTextImport } from "../../src/domain/import.js";
import { createAddDetailEditor, createDetailEditor, detailEditRows, saveDetailEditor, updateDetailEditor } from "../../src/state/detail-editor.js";

test("sentence highlighting preserves surrounding text, whitespace, and adjacent pairs", () => {
  assert.deepEqual(parseExampleSentence("She lives {near the station}."), [
    { text: "She lives ", highlight: false }, { text: "near the station", highlight: true }, { text: ".", highlight: false },
  ]);
  assert.deepEqual(parseExampleSentence("{ 猫 }{と犬}, {} too"), [
    { text: " 猫 ", highlight: true }, { text: "と犬", highlight: true },
    { text: ", ", highlight: false }, { text: " too", highlight: false },
  ]);
  assert.deepEqual(parseExampleSentence("{}"), []);
  for (const plain of ["plain text", "", "{unclosed", "unopened}", "{{nested}}", "{outer {inner} text}"]) {
    assert.equal(parseExampleSentence(plain), null, plain);
  }
});

test("sentence translations render as auxiliary italic spans while keywords remain highlighted", () => {
  assert.deepEqual(parseExampleSentence("She lives {near the station}. (translation)"), [
    { text: "She lives ", highlight: false },
    { text: "near the station", highlight: true },
    { text: ". ", highlight: false },
    { text: "translation", highlight: false, translation: true },
  ]);
  assert.deepEqual(parseExampleSentence("{word}(translation)"), [
    { text: "word", highlight: true },
    { text: "translation", highlight: false, translation: true },
  ]);
  for (const plain of ["(unclosed", "unopened)", "((nested))", "({cross})"]) {
    assert.equal(parseExampleSentence(plain), null, plain);
  }
});

test("independent complete pairs highlight alongside unmatched braces and nested groups", () => {
  assert.deepEqual(parseExampleSentence("} {yes} {{no}} {also} {broken"), [
    { text: "} ", highlight: false }, { text: "yes", highlight: true },
    { text: " {{no}} ", highlight: false }, { text: "also", highlight: true },
    { text: " {broken", highlight: false },
  ]);
  assert.deepEqual(parseExampleSentence("{broken {yes}"), [
    { text: "{broken ", highlight: false }, { text: "yes", highlight: true },
  ]);
});

test("styled wrapping preserves highlighting across line breaks and handles wide text", () => {
  const spans = parseExampleSentence("a {bcdef}!")!;
  assert.deepEqual(wrapStyledText(spans, 4, (text) => text.length), [
    [{ text: "a ", highlight: false }, { text: "bc", highlight: true }],
    [{ text: "def", highlight: true }, { text: "!", highlight: false }],
  ]);
  const wideMeasure = (text: string) => Array.from(text).reduce((sum, char) => sum + (char.charCodeAt(0) > 255 ? 2 : 1), 0);
  assert.deepEqual(wrapStyledText(parseExampleSentence("猫{と犬}。")!, 4, wideMeasure), [
    [{ text: "猫", highlight: false }, { text: "と", highlight: true }],
    [{ text: "犬", highlight: true }, { text: "。", highlight: false }],
  ]);
  assert.deepEqual(wrapStyledText([], 4, wideMeasure), [[]]);
  assert.deepEqual(spans, parseExampleSentence("a {bcdef}!"));
  assert.deepEqual(wrapStyledText(parseExampleSentence("a (bcdef)!")!, 4, (text) => text.length), [
    [{ text: "a ", highlight: false }, { text: "bc", highlight: false, translation: true }],
    [{ text: "def", highlight: false, translation: true }, { text: "!", highlight: false }],
  ]);
});

test("all five sentence presets use their identity, including renamed and collision-adjusted fields", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createWorkbook("English", "Word", "EN");
    const value = "A {sentence}.";
    const presets = workbook.metadataAttributes.filter((field) => /^example_sentence_[1-5]$/.test(field.presetKey ?? ""));
    assert.equal(presets.length, 5);
    const fields = presets.map((field, index) => ({ ...field, key: `collision_${index}`, label: `Renamed ${index}` }));
    const attributes = Object.fromEntries(fields.map((field) => [field.key, value]));
    const entry = repository.addEntry(workbook.id, "sentence", "a phrase");
    const sections = buildDetailSections({ ...workbook, metadataAttributes: fields }, { ...entry, attributes }, []);
    assert.deepEqual(sections.attributes, fields.map((field) => ({ key: field.label, value })));
    assert.deepEqual(buildDetailSections({ ...workbook, metadataAttributes: fields.map((field) => ({ ...field, active: false })) }, { ...entry, attributes }, []).attributes, []);
    const custom = { ...presets[0], presetKey: null, key: "custom" };
    assert.deepEqual(buildDetailSections({ ...workbook, metadataAttributes: [custom] }, { ...entry, attributes: { custom: value } }, []).attributes, [{ key: "Example Sentence 1", value }]);
    for (const raw of ["plain", "{broken", ""]) {
      assert.deepEqual(buildDetailSections({ ...workbook, metadataAttributes: [presets[0]] }, { ...entry, attributes: { [presets[0].key]: raw } }, []).attributes, [{ key: "Example Sentence 1", value: raw || "—" }]);
    }
  } finally { repository.close(); }
});

test("add, edit, and import keep sentence braces in storage and produce the same styled details", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    let workbook = repository.createWorkbook("English", "Word", "EN");
    workbook = repository.updateWorkbookAttributes(workbook.id, {
      vocabularyLabel: workbook.vocabularyLabel,
      fields: workbook.metadataAttributes.filter((field) => field.role !== "vocabulary").map((field) => field.presetKey ? { ...field, active: /^example_sentence_[1-5]$/.test(field.presetKey), label: field.presetKey === "example_sentence_1" ? "Usage" : field.label } : field),
    });
    const original = "She lives {near the station}.";
    let state = createAddDetailEditor(workbook);
    for (const value of ["near", "not far", ...Array(5).fill(original)]) {
      state = updateDetailEditor(state, { type: "change", value }, workbook, []);
      state = updateDetailEditor(state, { type: "move", delta: 1 }, workbook, []);
    }
    state = updateDetailEditor(state, { type: "exit" }, workbook, []);
    state = saveDetailEditor(state, workbook, (draft) => repository.addEntry(workbook.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds));
    assert.ok(state.original);
    const entry = state.original;
    for (let index = 1; index <= 5; index++) assert.equal(entry.attributes[`example_sentence_${index}`], original);
    let editor = createDetailEditor(entry, true);
    assert.equal(editor.draft.attributes.example_sentence_1, original);
    const changed = "She lives {nearby}, {too}.";
    for (const [index, row] of detailEditRows(workbook, []).entries()) {
      if (row.kind !== "attribute") continue;
      editor = updateDetailEditor(editor, { type: "move", delta: index - editor.selected }, workbook, []);
      editor = updateDetailEditor(editor, { type: "change", value: changed }, workbook, []);
    }
    editor = updateDetailEditor(editor, { type: "exit" }, workbook, []);
    editor = saveDetailEditor(editor, workbook, (draft, options) => repository.updateEntry(entry.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds, options));
    assert.equal(editor.mode, "view");
    const edited = editor.original;
    assert.ok(edited);
    for (let index = 1; index <= 5; index++) assert.equal(edited.attributes[`example_sentence_${index}`], changed);
    const expected = buildDetailSections(workbook, edited, []).attributes;
    assert.ok(expected.every((field) => field.value === changed));
    const labels = workbook.metadataAttributes.filter((field) => field.role === "optional" && field.active).map((field) => `${field.label}: ${changed}`).join("\n");
    const preview = parseLabeledTextImport(`Word: near\nPrimary Meaning: not far\n${labels}`, workbook, []);
    assert.equal(repository.importEntries(workbook.id, preview.entries).unchanged, 1);
    assert.deepEqual(buildDetailSections(workbook, repository.getEntry(entry.id)!, []).attributes, expected);
    const imported = parseLabeledTextImport(`Word: close\nPrimary Meaning: not far\n${labels}`, workbook, []);
    const result = repository.importEntries(workbook.id, imported.entries);
    assert.equal(result.added, 1);
    assert.deepEqual(buildDetailSections(workbook, result.entries[0], []).attributes, expected);
  } finally { repository.close(); }
});

test("a sentence without braces highlights the word where it appears as it is", () => {
  const words = (sentence: string, vocabulary: string) => highlightWord([{ text: sentence, highlight: false }], vocabulary).filter((span) => span.highlight).map((span) => span.text);
  assert.deepEqual(words("猫と猫がいる。", "猫"), ["猫", "猫"]);
  assert.deepEqual(words("航空便で送る。", "~便"), ["便"]);
  assert.deepEqual(words("Art is a start. Smart art.", "art"), ["Art", "art"]);
  assert.deepEqual(words("Is it (a+b)?", "a+b"), ["a+b"]);
  assert.deepEqual(words("本を読んだ。", "読む"), []); // Another form is left alone.
  assert.deepEqual(words("これは何ですか。", "か"), []); // A single kana is too often part of another word.
  const marked = parseExampleSentence("猫は{犬}と猫。")!;
  assert.deepEqual(highlightWord(marked, "猫"), marked); // The writer's own braces win.
});

test("a translation at the end leaves the sentence, and other parentheses stay", () => {
  assert.deepEqual(exampleSentence("窓を{閉め}た。 (I closed the window.)", "閉める"), {
    sentence: [{ text: "窓を", highlight: false }, { text: "閉め", highlight: true }, { text: "た。", highlight: false }], translation: "I closed the window.",
  });
  assert.deepEqual(exampleSentence("猫(ねこ)がいる。", "犬"), {
    sentence: [{ text: "猫", highlight: false }, { text: "ねこ", highlight: false, translation: true }, { text: "がいる。", highlight: false }], translation: "",
  });
  assert.deepEqual(exampleSentence("猫がいる。", "犬"), { sentence: [{ text: "猫がいる。", highlight: false }], translation: "" });
  assert.deepEqual(exampleSentence("(only this)", "犬"), { sentence: [{ text: "only this", highlight: false }], translation: "" });
});
