import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import type { EntryRow, EntryUpdateOptions, ImportEntryInput, TagType, WorkbookRow } from "../../src/data/db.js";
import { createAddDetailEditor, createDetailEditor, detailEditorKeyAction, detailExitChoices, readDetailDraft, saveDetailEditor, updateDetailEditor } from "../../src/state/detail-editor.js";
import type { DetailEditorAction, DetailEditorState } from "../../src/state/detail-editor.js";

const workbook: WorkbookRow = {
  id: 1, name: "Demo", wordCount: 1, createdAt: "", vocabularyLabel: "Word", vocabularyLanguageCode: null, vocabularyKind: "non_language", importFilePath: null, importDefaults: { source: "file", preserveTestData: true }, listOrder: "add_asc", dailyGoal: null, todayPracticeCount: 0, longerWaits: true, testSettings: { mode: "learn", types: ["meaning"], words: 15 },
  meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }, { position: 2, label: "Other meaning", languageCode: null }],
  metadataAttributes: [
    { key: "usage", role: "optional", label: "Usage", languageCode: null, required: false, visible: false, displayOrder: 1, presetKey: "example_sentence_1", active: true },
    { key: "inactive", role: "optional", label: "Inactive", languageCode: null, required: false, visible: false, displayOrder: 2, presetKey: "example_sentence_2", active: false },
  ],
};
const tagTypes: TagType[] = [
  { id: 1, workbookId: 1, name: "Visible", position: 1, visible: true, tags: [{ id: 10, tagTypeId: 1, name: "one" }, { id: 11, tagTypeId: 1, name: "two" }] },
  { id: 2, workbookId: 1, name: "Hidden", position: 2, visible: false, tags: [{ id: 20, tagTypeId: 2, name: "secret" }] },
  { id: 3, workbookId: 1, name: "Empty", position: 3, visible: false, tags: [] },
];
const entry: EntryRow = {
  id: 1, workbookId: 1, vocabulary: "near", meaning: "not far", meanings: ["not far", ""], kanaText: null, attributes: { usage: "Lives {nearby}.", inactive: " preserved " }, tags: [tagTypes[0].tags[0], tagTypes[1].tags[0]],
  createdAt: "", updatedAt: "", testCount: 5, errorCount: 1, correctStreak: 0, tier: "yellow", starred: false, reviewSoon: false, lastTested: "2026-10-30", nextTestDeadline: "2026-11-06",
};
const context = { workbook, tagTypes };
const act = (state: DetailEditorState, action: DetailEditorAction) => updateDetailEditor(state, action, context);
const write = (state: DetailEditorState, text: string) => act(state, { type: "change", text, cursor: text.length });
const replace = (state: DetailEditorState, from: string, to: string) => { assert.ok(state.text.includes(from), from); return write(state, state.text.replace(from, to)); };
const hasChanges = (state: DetailEditorState) => readDetailDraft(state, context).hasChanges;
const entryText = "Word: near\nMeaning: not far\nOther meaning: \nUsage: Lives {nearby}.\nVisible: one\nHidden: secret\nEmpty: ";

test("new drafts list every field, start on the word, and leave without saving when empty or discarded", () => {
  const blank = createAddDetailEditor(context);
  assert.equal(blank.mode, "edit");
  assert.equal(blank.original, null);
  assert.equal(blank.text, "Word: \nMeaning: \nOther meaning: \nUsage: \nVisible: \nHidden: \nEmpty: ");
  assert.equal(blank.cursor, "Word: ".length);
  assert.deepEqual(detailExitChoices(blank).map((choice) => choice.label), ["Save Changes", "Discard Changes", "Continue Editing"]);
  assert.equal(detailExitChoices(createDetailEditor(entry, context)).length, 4);
  for (const untouched of [blank, write(blank, ""), write(blank, "Word: \n\nMeaning:")]) assert.equal(act(untouched, { type: "exit" }).mode, "cancelled");
  const confirmation = act(replace(blank, "Word: ", "Word: new"), { type: "exit" });
  assert.equal(confirmation.mode, "confirm");
  assert.equal(act(confirmation, { type: "moveChoice", delta: -1 }).exitChoice, 2);
  assert.equal(act(confirmation, { type: "discard" }).mode, "cancelled");
  assert.match(act(confirmation, { type: "continue" }).text, /^Word: new\n/);
});

test("creation needs a word and keeps the draft after a failure for another try", () => {
  let state = write(createAddDetailEditor(context), "Meaning: meaning");
  let writes = 0;
  const fail = () => { writes++; throw new Error("Save failed"); };
  state = saveDetailEditor(act(state, { type: "exit" }), context, fail);
  assert.match(state.error, /Vocabulary is required/);
  assert.equal(act(state, { type: "change", text: state.text, cursor: 0 }).error, state.error); // Moving the caret keeps it in view.
  assert.equal(writes, 0);
  state = write(state, "Meaning: meaning\nWord: word");
  assert.equal(state.error, "");
  state = saveDetailEditor(act(state, { type: "exit" }), context, fail);
  assert.deepEqual([state.mode, state.error, state.text, writes], ["edit", "Save failed", "Meaning: meaning\nWord: word", 1]);
  state = saveDetailEditor(act(state, { type: "exit" }), context, (draft) => ({ ...entry, ...draft, tags: [] }));
  assert.equal(state.mode, "view");
  assert.ok(state.original);
});

test("text that cannot be read, or would be left out, starts the exit prompt on going back", () => {
  const editing = createDetailEditor(entry, context, true);
  const cases: Array<[string, RegExp, boolean]> = [
    [`${entryText}\nmore`, /^Line 8: no ":"/, true],
    [`${entryText}\nMeaning: again`, /^Line 8: field "Meaning" appears more than once$/, true],
    ["Word: a\nMeaning: b\n\nWord: c\nMeaning: d", /^This page takes one word\. Use \/import paste for several\.$/, true],
    [entryText.replace("Usage:", "Usge:"), /unknown field "Usge"\. Did you mean "Usage"\?, which is left out$/, false],
    [entryText.replace("secret", "secrte"), /unknown Hidden tag "secrte"/, false],
  ];
  for (const [text, problem, refused] of cases) {
    const state = act(write(editing, text), { type: "exit" });
    assert.match(readDetailDraft(state, context).problem, problem);
    assert.equal(detailExitChoices(state)[state.exitChoice].action, "continue");
    let writes = 0;
    const saved = saveDetailEditor({ ...state, exitChoice: 0 }, context, () => { writes++; return entry; });
    assert.equal(writes, refused ? 0 : 1);
    if (refused) assert.match(saved.error, problem);
  }
});

test("new drafts stage tags and insert only on confirmation, then become existing-entry editors", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createConfiguredWorkbook({
      name: "Empty", vocabularyKind: "non_language", vocabularyLabel: "Word", vocabularyLanguageCode: null,
      meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }],
      optionalAttributes: [], presetAttributes: [],
      tagTypes: [{ name: "Labels", visible: true, tags: [{ name: "one" }] }],
    });
    const types = repository.listTagTypes(workbook.id);
    const context = { workbook, tagTypes: types };
    const update = (state: DetailEditorState, action: DetailEditorAction) => updateDetailEditor(state, action, context);
    let writes = 0;
    const insert = (draft: ImportEntryInput) => {
      writes++;
      return repository.addEntry(workbook.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds);
    };
    let state = update(createAddDetailEditor(context), { type: "change", text: "Word:  word \nMeaning:  meaning ", cursor: 0 });
    state = update(state, { type: "openTags", tagType: types[0] });
    state = update(state, { type: "toggleTag" });
    assert.equal(repository.listEntries(workbook.id).length, 0);
    assert.equal(saveDetailEditor(state, context, insert), state);
    state = update(state, { type: "exit" });
    assert.match(state.text, /\nLabels: one$/); // The line was missing.
    state = saveDetailEditor(state, context, insert);
    assert.equal(state.mode, "view");
    assert.ok(state.original);
    assert.equal(state.original.vocabulary, "word");
    assert.equal(state.original.meaning, "meaning");
    assert.deepEqual(state.original.tags.map((tag) => tag.name), ["one"]);
    assert.equal(state.original.testCount, 0);
    assert.equal(state.original.tier, "gray");
    assert.equal(state.original.nextTestDeadline, null);
    assert.equal(saveDetailEditor(state, context, insert), state);
    assert.equal(writes, 1);
    const id = state.original.id;
    state = update(state, { type: "begin" });
    assert.equal(detailExitChoices(state).length, 4);
    state = update(state, { type: "change", text: "Word: updated", cursor: 0 });
    state = saveDetailEditor(update(state, { type: "exit" }), context, (draft, options) =>
      repository.updateEntry(id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds, options));
    assert.equal(repository.listEntries(workbook.id).length, 1);
    assert.equal(state.original?.id, id);
    assert.equal(state.original?.vocabulary, "updated");
    assert.equal(state.original?.meaning, ""); // As in an import, a line that is gone clears its value.
  } finally { repository.close(); }
});

test("editing lists hidden and empty tag types, leaves out inactive attributes, and exits when nothing changed", () => {
  const initial = createDetailEditor(entry, context);
  const editing = act(initial, { type: "begin" });
  assert.equal(editing.mode, "edit");
  assert.equal(editing.text, entryText);
  assert.equal(editing.cursor, "Word: near".length);
  assert.equal(act(editing, { type: "exit" }).mode, "view");
  assert.equal(initial.mode, "view");
  const reordered = write(editing, entryText.split("\n").reverse().join("\n\n"));
  assert.equal(hasChanges(reordered), false);
});

test("changes compare with the saved word, and inactive attributes keep their value", () => {
  let state = replace(createDetailEditor(entry, context, true), "near\n", "nearer\n");
  assert.deepEqual([...readDetailDraft(state, context).lines], [1]);
  state = replace(state, "Lives {nearby}.", "");
  assert.deepEqual(readDetailDraft(state, context).changed, ["Word"]);
  assert.deepEqual(readDetailDraft(state, context).cleared, ["Usage"]);
  let saved: ImportEntryInput | undefined;
  saveDetailEditor(act(state, { type: "exit" }), context, (draft) => { saved = draft; return entry; });
  assert.deepEqual(saved, { vocabulary: "nearer", meanings: ["not far", ""], attributes: { usage: "", inactive: " preserved " }, tagIds: [10, 20] });
  assert.equal(hasChanges(write(state, entryText)), false);
  assert.deepEqual(entry.attributes, { usage: "Lives {nearby}.", inactive: " preserved " });
});

test("tag picker stages only its type, supports cancellation, and ignores assignment order", () => {
  const original = createDetailEditor(entry, context, true);
  let state = act(original, { type: "openTags", tagType: tagTypes[0] });
  assert.deepEqual(state.picker?.tagIds, [10]);
  state = act(state, { type: "move", delta: 1 });
  state = act(state, { type: "toggleTag" });
  assert.equal(state.text, entryText);
  assert.deepEqual(act(state, { type: "cancelTags" }), original);
  state = act(state, { type: "acceptTags" });
  assert.equal(state.text, entryText.replace("Visible: one", "Visible: one, two"));
  assert.equal(state.text.slice(0, state.cursor).split("\n").at(-1), "Visible: one, two");
  assert.deepEqual([...readDetailDraft(state, context).lines], [5]);
  assert.equal(hasChanges(replace(state, "one, two", "two、one、two")), true);
  assert.equal(hasChanges(replace(state, "one, two", "one、one")), false);
  state = act(state, { type: "openTags", tagType: tagTypes[2] });
  assert.equal(act(state, { type: "toggleTag" }), state);
  assert.equal(act(act(original, { type: "openTags", tagType: tagTypes[2] }), { type: "exit" }).mode, "view");
});

test("Ctrl+S in the picker stages pending selections before showing exit confirmation", () => {
  let state = act(createDetailEditor(entry, context, true), { type: "openTags", tagType: tagTypes[1] });
  state = act(state, { type: "toggleTag" });
  state = act(state, { type: "exit" });
  assert.equal(state.mode, "confirm");
  assert.deepEqual(readDetailDraft(state, context).cleared, ["Hidden"]);
});

test("exit confirmation supports continue, discard, and unchanged exits without writing", () => {
  let state = replace(createDetailEditor(entry, context, true), "near", "changed");
  let writes = 0;
  const save = () => { writes++; return entry; };
  assert.equal(saveDetailEditor(state, context, save), state);
  state = act(state, { type: "exit" });
  assert.equal(state.mode, "confirm");
  assert.equal(state.exitChoice, 0);
  assert.equal(detailExitChoices(state)[act({ ...state, mode: "edit" }, { type: "exit", repeated: true }).exitChoice].action, "continue");
  state = act(state, { type: "moveChoice", delta: -1 });
  assert.equal(state.exitChoice, 3);
  assert.equal(saveDetailEditor(state, context, save), state);
  assert.equal(act(state, { type: "moveChoice", delta: 1 }).exitChoice, 0);
  const discardChoice = act(state, { type: "moveChoice", delta: -1 });
  assert.equal(discardChoice.exitChoice, 2);
  assert.equal(saveDetailEditor(discardChoice, context, save), discardChoice);
  state = act(state, { type: "continue" });
  assert.equal(state.mode, "edit");
  assert.match(state.text, /^Word: changed\n/);
  state = act(state, { type: "exit" });
  state = act(state, { type: "discard" });
  assert.equal(state.mode, "view");
  assert.equal(state.text, entryText);
  assert.equal(writes, 0);
});

test("keyboard ownership keeps entry navigation out of edit, picker, and confirmation modes", () => {
  assert.deepEqual(detailEditorKeyAction("view", "e", { ctrl: true }), { type: "begin" });
  for (const key of [{ escape: true }, { ctrl: true }]) assert.deepEqual(detailEditorKeyAction("edit", "s", key), { type: "exit" });
  for (const key of [{ upArrow: true }, { downArrow: true }, { return: true }]) assert.equal(detailEditorKeyAction("edit", "", key), null); // The text editor's own keys.
  assert.deepEqual(detailEditorKeyAction("tags", "", { escape: true }), { type: "cancelTags" });
  assert.deepEqual(detailEditorKeyAction("tags", "s", { ctrl: true }), { type: "exit" });
  assert.deepEqual(detailEditorKeyAction("confirm", "", { escape: true }), { type: "continue" });
  assert.equal(detailEditorKeyAction("confirm", "", { return: true }), "confirmChoice");
  for (const mode of ["edit", "tags", "confirm"] as const) {
    assert.equal(detailEditorKeyAction(mode, "", { leftArrow: true }), null);
    assert.equal(detailEditorKeyAction(mode, "", { rightArrow: true }), null);
  }
});

for (const preserveTestData of [true, false]) {
  test(`confirmed saving ${preserveTestData ? "preserves" : "resets"} learning state; discard leaves the database untouched`, () => {
    const repository = new VocabularyRepository(":memory:");
    try {
      const workbook = repository.createWorkbook("Editor");
      const added = repository.addEntry(workbook.id, "word", "meaning");
      const [original] = repository.completePracticeSession(workbook.id, [{ entryId: added.id, answers: [false, true] }], "2026-10-30");
      const context = { workbook, tagTypes: [] };
      const update = (state: DetailEditorState, action: DetailEditorAction) => updateDetailEditor(state, action, context);
      const change = (state: DetailEditorState) => update(state, { type: "change", text: state.text.replace(/^(.*?:).*/, "$1  changed "), cursor: 0 });
      const write = (draft: ImportEntryInput, options: EntryUpdateOptions) => {
        assert.equal(options.preserveTestData, preserveTestData);
        return repository.updateEntry(added.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds, options);
      };
      let state = change(createDetailEditor(original, context, true));
      assert.deepEqual(repository.getEntry(added.id), original);
      assert.deepEqual(update(update(state, { type: "exit" }), { type: "discard" }).original, original);
      state = update(state, { type: "exit" });
      if (!preserveTestData) state = update(state, { type: "moveChoice", delta: 1 });
      state = saveDetailEditor(state, context, write);
      assert.equal(state.mode, "view");
      assert.ok(state.original);
      assert.equal(state.original.vocabulary, "changed");
      assert.equal(state.original.tier, preserveTestData ? original.tier : "gray");
      assert.equal(state.original.testCount, preserveTestData ? original.testCount : 0);
      assert.equal(state.original.lastTested, preserveTestData ? original.lastTested : null);
      assert.deepEqual(repository.getEntry(added.id), state.original);
      assert.equal(readDetailDraft(state, context).hasChanges, false);
      const [tested] = repository.completePracticeSession(workbook.id, [{ entryId: added.id, answers: [true] }], "2026-10-31");
      state = change(createDetailEditor(tested, context, true));
      state = update(state, { type: "exit" });
      if (!preserveTestData) state = update(state, { type: "moveChoice", delta: 1 });
      state = saveDetailEditor(state, context, write);
      assert.deepEqual(state.original, tested);
    } finally { repository.close(); }
  });
}
