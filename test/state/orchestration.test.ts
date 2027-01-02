import assert from "node:assert/strict";
import test from "node:test";
import type { EntryRow, WorkbookRow } from "../../src/data/db.js";
import { parseLabeledTextImport } from "../../src/domain/import.js";
import { groupSavedWords } from "../../src/domain/saved-words.js";
import { countImportText, filterImportRows, type ImportPreviewMode } from "../../src/state/import-preview.js";
import { createInitialState, update, visibleListEntries, type Intent, type OrchestrationState } from "../../src/state/orchestration.js";
import { importSummaryLines, importTextSummary } from "../../src/ui/display/import-display.js";
import { meaningQuestion } from "../support/questions.js";

const workbook: WorkbookRow = { id: 1, name: "Demo", wordCount: 0, createdAt: "", vocabularyLabel: "Vocabulary", vocabularyLanguageCode: "EN", vocabularyKind: "preset_language", importFilePath: null, importDefaults: { source: "file", preserveTestData: true }, listOrder: "add_asc", dailyGoal: null, todayPracticeCount: 0, longerWaits: true, testSettings: { mode: "learn", types: ["meaning"], words: 15 }, meaningAttributes: [{ position: 1, label: "Primary Meaning", languageCode: null }, { position: 2, label: "Secondary Meaning", languageCode: null }], metadataAttributes: [{ key: "note", role: "optional", label: "Note", languageCode: null, required: false, visible: true, displayOrder: 1 }] };
const entry = (id: number, vocabulary: string): EntryRow => ({ id, workbookId: 1, vocabulary, meaning: "meaning", meanings: ["meaning", ""], kanaText: null, attributes: {}, tags: [], createdAt: "", updatedAt: "", testCount: 0, errorCount: 0, tier: "gray", correctStreak: 0, starred: false, reviewSoon: false, lastTested: null, nextTestDeadline: null });

test("search resets page", () => {
  const state = { ...createInitialState({ ...workbook, metadataAttributes: [{ key: "vocab", role: "vocabulary", label: "Vocabulary", languageCode: null, required: true, visible: true, displayOrder: 0 }] }, [entry(1, "alpha")]), pageIndex: 4 };
  const transition = update(state, { type: "searchChanged", query: "alp" });
  assert.equal(transition.state.activeSearchQuery, "alp");
  assert.equal(transition.state.pageIndex, 0);
  assert.equal(transition.state.selectedEntryId, 1);
});

test("a search reads the other workbooks once, and can list their matches after its own", () => {
  const vocab = { key: "vocab", role: "vocabulary" as const, label: "Vocabulary", languageCode: null, required: true, visible: true, displayOrder: 0 };
  const searchable = { ...workbook, metadataAttributes: [vocab] };
  const other = (id: number, vocabulary: string) => ({ ...entry(id, vocabulary), workbookId: 2 });
  let state = createInitialState(searchable, [entry(1, "match1"), entry(2, "unrelated")], [], 2, undefined, [{ ...searchable, id: 2, name: "N5" }]);
  const searched = update(state, { type: "searchChanged", query: "match" });
  assert.deepEqual(searched.effects, [{ type: "loadOtherWords", workbookId: 1 }]);
  const words = { entries: [other(11, "match2"), other(12, "match3"), other(13, "different")], tagTypes: [] };
  state = update(searched.state, { type: "otherWordsLoaded", words }).state;
  assert.deepEqual(visibleListEntries(state).map(({ id }) => id), [1]); // They wait until they are asked for.
  assert.equal(update(state, { type: "commandSubmitted", raw: "/delete 11" }).state.message?.tone, "error");
  state = update(state, { type: "searchScopeSwitched" }).state;
  assert.deepEqual(visibleListEntries(state).map(({ id }) => id), [1, 11, 12]);
  assert.equal(state.selectedEntryId, 1);
  assert.deepEqual(update(state, { type: "searchChanged", query: "match3" }).effects, []);

  state = update(state, { type: "pageChanged", delta: 1 }).state;
  assert.deepEqual([state.pageIndex, state.selectedEntryId], [1, 12]);
  const narrowed = update(state, { type: "searchScopeSwitched" }).state;
  assert.deepEqual([narrowed.pageIndex, narrowed.selectedEntryId], [0, 1]);

  const asked = update(state, { type: "commandSubmitted", raw: "/delete 12" }).state;
  assert.equal(asked.message?.text, "Delete match3 and its test history from N5?");
  const deleted = update(asked, { type: "deleteConfirmed" }).state;
  assert.deepEqual(deleted.otherWords?.entries.map(({ id }) => id), [11, 13]);
  assert.equal(deleted.selectedEntryId, 11);

  const ordered = update(state, { type: "listOrderSaved", workbook: searchable, entries: state.entries });
  assert.deepEqual([ordered.state.otherWords, ordered.effects], [null, [{ type: "loadOtherWords", workbookId: 1 }]]);
  const cleared = update(state, { type: "searchCleared" }).state;
  assert.deepEqual([cleared.searchOthers, cleared.activeSearchQuery, visibleListEntries(cleared).length], [false, "", 2]);
});

test("list navigation and resets use filtered entries and preserve command drafts", () => {
  const entries = Array.from({ length: 50 }, (_, index) => entry(index + 1, index % 2 === 0 ? `match${index}` : `other${index}`));
  const searchableWorkbook = { ...workbook, metadataAttributes: [{ key: "vocab", role: "vocabulary" as const, label: "Vocabulary", languageCode: null, required: true, visible: true, displayOrder: 0 }] };
  let state = { ...createInitialState(searchableWorkbook, entries), commandBuffer: "draft" };
  state = update(state, { type: "listFocusMoved", delta: -1 }).state;
  assert.equal(state.inputFocus, "search");
  assert.equal(state.commandBuffer, "draft");
  state = update(state, { type: "searchChanged", query: "match" }).state;
  assert.equal(state.selectedEntryId, 1);
  state = update(state, { type: "listFocusMoved", delta: -1 }).state;
  assert.equal(state.inputFocus, "table");
  assert.equal(state.selectedEntryId, 39);
  state = update(state, { type: "pageChanged", delta: 1 }).state;
  assert.equal(state.pageIndex, 1);
  assert.equal(state.selectedEntryId, 49);
  assert.equal(update(state, { type: "pageChanged", delta: 1 }).state.pageIndex, 1);
  state = update(state, { type: "searchChanged", query: "missing" }).state;
  assert.equal(state.pageIndex, 0);
  assert.equal(state.selectedEntryId, null);
  assert.equal(state.inputFocus, "search");
  state = update(state, { type: "searchChanged", query: "match" }).state;
  state = update(state, { type: "listOrderSaved", workbook: { ...searchableWorkbook, listOrder: "add_desc" }, entries: [...entries].reverse() }).state;
  assert.equal(state.pageIndex, 0);
  assert.equal(state.selectedEntryId, 49);
  state = update(state, { type: "entriesLoaded", entries: [] }).state;
  assert.equal(state.selectedEntryId, null);
  assert.equal(state.pageIndex, 0);
});

test("delete asks first, and selects the next word afterwards", () => {
  let state = update(createInitialState(workbook, [entry(3, "gamma")]), { type: "commandSubmitted", raw: "/delete 3" }).state;
  assert.equal(state.mode.kind, "delete");
  assert.deepEqual(state.message, { text: "Delete #3 gamma and its test history?", tone: "question" });
  state = update(state, { type: "modeCancelled" }).state;
  assert.equal(state.mode.kind, "command");
  assert.equal(state.message, null);
  assert.deepEqual(update(state, { type: "deleteConfirmed" }).effects, []);
  const words = [entry(1, "alpha"), entry(2, "beta"), entry(3, "gamma")];
  for (const [id, next] of [[2, 3], [3, 2]]) {
    state = { ...createInitialState(workbook, words), selectedEntryId: id };
    const transition = send(state, { type: "selectedCommandStarted", buffer: "/delete" }, { type: "commandSubmitted", raw: `/delete ${id}` });
    const deleted = update(transition, { type: "deleteConfirmed" });
    assert.equal(deleted.effects[0]?.type, "deleteEntry");
    assert.equal(deleted.state.selectedEntryId, next);
    assert.equal(deleted.state.inputFocus, "table");
  }
});

test("a command started from a word returns to that word when it is cleared or cancelled", () => {
  const words = [entry(1, "alpha"), entry(2, "beta"), entry(3, "gamma")];
  const typing = update({ ...createInitialState(workbook, words), inputFocus: "table", selectedEntryId: 2 }, { type: "selectedCommandStarted", buffer: "/" }).state;
  assert.equal(typing.inputFocus, "command");
  assert.equal(typing.commandForSelected, true);
  for (const state of [
    update(typing, { type: "commandChanged", buffer: "" }).state,
    send(typing, { type: "commandSubmitted", raw: "/list" }, { type: "modeCancelled" }),
  ]) {
    assert.equal(state.inputFocus, "table");
    assert.equal(state.selectedEntryId, 2);
    assert.equal(state.commandForSelected, false);
    assert.equal(state.commandBuffer, "");
  }
  const moved = update(typing, { type: "listFocusMoved", delta: 1 }).state;
  assert.equal(moved.selectedEntryId, 3);
  assert.equal(moved.commandForSelected, false);
  const typed = update(createInitialState(workbook, words), { type: "commandChanged", buffer: "/li" }).state;
  assert.equal(update(typed, { type: "commandChanged", buffer: "" }).state.inputFocus, "command");
});

const importFile = (...words: string[]) => parseLabeledTextImport(words.map((word) => `Vocabulary: ${word}`).join("\n\n"), workbook, []);

/** Opens a preview the way /import does, ignoring the file system. */
function openPreview(text: string, entries: EntryRow[] = [], path = "words.txt"): OrchestrationState {
  const loading = update(createInitialState(workbook, entries), { type: "importPathLoadRequested", path }).state;
  return update(loading, { type: "importPreviewLoaded", requestId: loading.importRequestId, path, preview: parseLabeledTextImport(text, workbook, []), existing: entries }).state;
}
function previewMode(state: OrchestrationState): ImportPreviewMode {
  assert.ok(state.mode.kind === "importPreview");
  return state.mode;
}
const send = (state: OrchestrationState, ...intents: Intent[]) => intents.reduce((current, intent) => update(current, intent).state, state);

test("import request ids ignore stale results and commit refreshes", () => {
  let state = update(createInitialState(workbook), { type: "importPathLoadRequested", path: "one.txt" }).state;
  const first = state.importRequestId;
  state = update(state, { type: "importPathLoadRequested", path: "two.txt" }).state;
  const stale = update(state, { type: "importPreviewLoaded", requestId: first, path: "one.txt", preview: importFile("one"), existing: [] });
  assert.equal(stale.state.mode.kind, "importLoading");
  const current = update(state, { type: "importPreviewLoaded", requestId: state.importRequestId, path: "two.txt", preview: importFile("two"), existing: [] });
  assert.equal(current.state.mode.kind, "importPreview");
  const commit = update(current.state, { type: "importConfirmed" });
  assert.equal(commit.effects[0]?.type, "commitImport");
  const done = update(commit.state, { type: "importCommitted", message: "Added 1.", importFilePath: "two.txt" });
  assert.equal(done.state.mode.kind, "command");
  assert.equal(done.state.workbook.importFilePath, "two.txt");
  assert.deepEqual(done.effects, [{ type: "loadEntries", workbookId: workbook.id, message: "Added 1." }]);
});

test("practice initial scoring and empty candidates are explicit", () => {
  let state = createInitialState(workbook);
  state = update(state, { type: "practiceStarted", questions: [] }).state;
  assert.equal(state.practice.phase, "empty");
  state = update(state, { type: "practiceStarted", questions: [entry(1, "answer")].map(meaningQuestion) }).state;
  let transition = update(state, { type: "practiceAnswerSubmitted", answer: "answer" });
  assert.deepEqual(transition.effects, []);
  state = transition.state;
  assert.equal(state.practice.score, 1);
});

test("practice candidate loading is an effect and commit failures stay visible", () => {
  let state = createInitialState(workbook);
  let transition = update(state, { type: "practiceQuestionsRequested", workbookId: workbook.id, settings: workbook.testSettings });
  assert.equal(transition.effects[0]?.type, "loadPracticeQuestions");
  state = send(openPreview("Vocabulary: word"), { type: "importConfirmed" });
  transition = update(state, { type: "importCommitFailed", error: "Import failed; no entries were written." });
  assert.equal(previewMode(transition.state).error, "Import failed; no entries were written.");
});

test("saving an import blocks other input, and a failure restores the preview", () => {
  const open = send(openPreview("Vocabulary: a\n\nVocabulary: b"), { type: "importRecordToggled" }, { type: "importTestDataToggled" });
  const saving = update(open, { type: "importConfirmed" });
  assert.ok(saving.effects[0]?.type === "commitImport");
  assert.equal(saving.effects[0].options.preserveTestData, false);
  assert.deepEqual(saving.effects[0].options.leftOut?.map((item) => item.vocabulary), ["a"]);
  assert.deepEqual(saving.effects[0].entries.map((item) => item.vocabulary), ["b"]);
  for (const intent of [{ type: "importConfirmed" }, { type: "modeCancelled" }, { type: "importRecordToggled" }, { type: "importReloadRequested" }, { type: "commandSubmitted", raw: "/import" }] as const) {
    assert.deepEqual(update(saving.state, intent), { state: saving.state, effects: [] });
  }
  const failed = update(saving.state, { type: "importCommitFailed", error: "Write failed" }).state;
  assert.deepEqual(failed.mode, { ...previewMode(open), pending: undefined, error: "Write failed" });
  assert.equal(update(failed, { type: "importConfirmed" }).effects[0]?.type, "commitImport");
});

test("import focus skips choices without an effect and never enters an empty list", () => {
  let state = openPreview("Vocabulary: a\n\nVocabulary: b");
  assert.equal(previewMode(state).focus, "filters");
  state = send(state, { type: "importPreviewMoved", delta: -1 });
  assert.equal(previewMode(state).focus, "remember"); // No saved word changes, so the test data choice is skipped.
  state = send(state, { type: "importPreviewMoved", delta: -1 }, { type: "importPathBufferChanged", path: "other.txt" });
  const unloaded = update(state, { type: "importConfirmed" });
  assert.deepEqual(unloaded.effects, []);
  assert.match(previewMode(unloaded.state).error!, /Press Enter to load this file/);
  state = send(state, { type: "importPreviewMoved", delta: 1 }, { type: "importPreviewMoved", delta: 1 });
  assert.equal(previewMode(state).pathBuffer, "words.txt");
  const empty = send(state, { type: "importPreviewFilterChanged", filter: "problems" }, { type: "importPreviewMoved", delta: 1 });
  assert.equal(previewMode(empty).focus, "filters");
  state = send(state, { type: "importPreviewMoved", delta: 1 }, { type: "importPreviewPageChanged", delta: 1, pageSize: 10 });
  assert.deepEqual([previewMode(state).focus, previewMode(state).selected], ["records", 2]);
  state = send(state, { type: "importPreviewMoved", delta: -1 }, { type: "importPreviewMoved", delta: -1 });
  assert.equal(previewMode(state).focus, "filters");
});

test("leaving a record out updates the records after it, and nothing left stops the import", () => {
  let state = openPreview("Vocabulary: a\nPrimary Meaning: 1\n\nVocabulary: a\nPrimary Meaning: 2\n\nPrimary Meaning: lost");
  const statuses = () => previewMode(state).rows.map((row) => [row.status, row.excluded, row.repeatsLine]);
  assert.deepEqual(statuses(), [["new", false, undefined], ["changed", false, 1], ["skipped", false, undefined]]);
  state = send(state, { type: "importRecordToggled" });
  assert.deepEqual(statuses(), [["new", true, undefined], ["new", false, undefined], ["skipped", false, undefined]]);
  state = send(state, { type: "importPreviewMoved", delta: 1 }, { type: "importPreviewMoved", delta: 1 }, { type: "importRecordToggled" });
  const none = update(state, { type: "importConfirmed" });
  assert.deepEqual(none.effects, []);
  assert.equal(previewMode(none.state).error, "There is nothing to import.");
  state = send(state, { type: "importPreviewMoved", delta: 1 }, { type: "importRecordToggled" });
  assert.deepEqual(previewMode(state).excluded, [1, 2]); // An unreadable record cannot be included.
});

test("reloading keeps choices for the same words, and a failed load keeps the preview", () => {
  const open = send(openPreview("Vocabulary: a\n\nVocabulary: b"), { type: "importPreviewMoved", delta: 1 }, { type: "importPreviewMoved", delta: 1 }, { type: "importRecordToggled" }, { type: "importRememberToggled" });
  const reload = update(open, { type: "importReloadRequested" });
  assert.deepEqual(reload.effects.map((effect) => effect.type), ["loadImportPreview"]);
  const load = (path: string, words: string[]) => previewMode(send(reload.state, { type: "importPreviewLoaded", requestId: reload.state.importRequestId, path, preview: importFile(...words), existing: [] }));
  const shifted = load("words.txt", ["added", "a", "b"]);
  assert.deepEqual([shifted.excluded, shifted.remember, shifted.focus, shifted.pending], [[3], true, "records", undefined]);
  const other = load("other.txt", ["a", "b"]);
  assert.deepEqual([other.excluded, other.remember, other.focus], [[], false, "filters"]);
  const failed = previewMode(send(reload.state, { type: "importLoadFailed", requestId: reload.state.importRequestId, path: "words.txt", error: "gone" }));
  assert.match(failed.error!, /Could not load 'words.txt': gone/);
  assert.deepEqual(failed.rows, previewMode(open).rows);
});

test("pasted text goes through the import preview, keeps choices while it is edited, and is cleared once imported", () => {
  let state = send(createInitialState(workbook, [entry(1, "a")]), { type: "commandSubmitted", raw: "/import" });
  assert.equal(state.mode.kind, "importText"); // No default file, so there is nothing to open.
  const empty = send(state, { type: "importDraftPreviewed" });
  assert.ok(empty.mode.kind === "importText" && /at least one record/.test(empty.mode.error!));
  state = send(state, { type: "importDraftChanged", text: "Vocabulary: a\n\nVocabulary: b\n\nVocabulary: c" }, { type: "importDraftPreviewed" });
  assert.deepEqual([previewMode(state).pasted, previewMode(state).rows.map((row) => row.status)], [true, ["changed", "new", "new"]]);
  state = send(state, { type: "importPreviewMoved", delta: 1 }, { type: "importPreviewMoved", delta: 1 }, { type: "importRecordToggled" }, { type: "importTextOpened" });
  assert.ok(state.mode.kind === "importText" && state.mode.line === 2);
  state = send(state, { type: "importDraftChanged", text: "Vocabulary: added\n\nVocabulary: a\n\nVocabulary: b" }, { type: "importDraftPreviewed" });
  assert.deepEqual(previewMode(state).excluded, [3]);
  assert.deepEqual(update(state, { type: "importReloadRequested" }).effects, []);
  const saving = update(state, { type: "importConfirmed" });
  assert.ok(saving.effects[0]?.type === "commitImport" && !saving.effects[0].remember);
  assert.deepEqual(saving.effects[0].entries.map((item) => item.vocabulary), ["added", "a"]);
  assert.notEqual(update(saving.state, { type: "importCommitFailed", error: "Write failed" }).state.importDraft, "");
  assert.equal(update(saving.state, { type: "importCommitted", message: "Done", importFilePath: null }).state.importDraft, "");
});

test("switching the import source keeps the text and the open file", () => {
  let state = send(openPreview("Vocabulary: a"), { type: "importSourceSwitched" }, { type: "importDraftChanged", text: "Vocabulary: b" }, { type: "importSourceSwitched" });
  assert.deepEqual([previewMode(state).path, previewMode(state).focus], ["words.txt", "source"]);
  state = send(state, { type: "importSourceSwitched" });
  assert.deepEqual([state.mode.kind, state.importDraft], ["importText", "Vocabulary: b"]);
  // Without a file to open, the file side starts on an empty path.
  state = send(createInitialState(workbook), { type: "importTextOpened" }, { type: "importSourceSwitched" });
  assert.deepEqual([previewMode(state).path, previewMode(state).focus, previewMode(state).rows], ["", "path", []]);
  assert.match(previewMode(send(state, { type: "importConfirmed" })).error!, /nothing to import/);
  const saved = update(send(createInitialState({ ...workbook, importFilePath: "saved.txt" }), { type: "commandSubmitted", raw: "/import paste" }), { type: "importSourceSwitched" });
  assert.equal(saved.effects[0]?.type, "loadImportPreview");
});

test("import starts from the workbook's defaults, and choices made in the screen only last for that import", () => {
  const custom: WorkbookRow = { ...workbook, importFilePath: "saved.txt", importDefaults: { source: "paste", preserveTestData: false } };
  let state = send(createInitialState(custom, [entry(1, "a")]), { type: "commandSubmitted", raw: "/import" });
  assert.equal(state.mode.kind, "importText"); // Even though there is a default file.
  state = send(state, { type: "importDraftChanged", text: "Vocabulary: a" }, { type: "importDraftPreviewed" });
  assert.equal(previewMode(state).preserveTestData, false);
  // Switching the source keeps the choice made for this import.
  state = send(state, { type: "importTestDataToggled" }, { type: "importSourceSwitched" }, { type: "importSourceSwitched" });
  assert.equal(state.mode.kind, "importLoading");
  state = send(state, { type: "importPreviewLoaded", requestId: state.importRequestId, path: "saved.txt", preview: importFile("a"), existing: [entry(1, "a")] });
  assert.deepEqual([previewMode(state).pasted, previewMode(state).preserveTestData], [false, true]);
  state = send(state, { type: "modeCancelled" }, { type: "commandSubmitted", raw: "/import" }, { type: "importDraftPreviewed" });
  assert.equal(previewMode(state).preserveTestData, false);
  assert.deepEqual(state.workbook.importDefaults, custom.importDefaults);
});

test("a word that another workbook has is left out of an import until it is included", () => {
  const n5 = (vocabulary: string) => ({ entryId: 90, workbookId: 9, workbookName: "N5", vocabulary, kana: "", meaning: "meaning" });
  const existing = [entry(1, "both")];
  const initial = createInitialState(workbook, existing, [], undefined, groupSavedWords([n5("both"), n5("か\u3099"), n5("later")]));
  const load = (state: OrchestrationState, text: string) => {
    const loading = update(state, { type: "importPathLoadRequested", path: "words.txt" }).state;
    return update(loading, { type: "importPreviewLoaded", requestId: loading.importRequestId, path: "words.txt", preview: parseLabeledTextImport(text, workbook, []), existing }).state;
  };
  let state = load(initial, "Vocabulary: が\n\nVocabulary: both\n\nVocabulary: new");
  assert.deepEqual(previewMode(state).excluded, [1]); // A word of this workbook is updated as before.
  assert.deepEqual(previewMode(state).rows.map((row) => row.elsewhere?.[0].workbookName), ["N5", undefined, undefined]);
  assert.deepEqual(filterImportRows(previewMode(state).rows, "problems").map((row) => row.record.vocabulary), ["が"]);
  assert.match(importSummaryLines(previewMode(state)).map(({ text }) => text).join("\n"), /adds 1 word.*updates 1[\s\S]*\nLeaves out 1 word that another workbook has/);
  assert.equal(importTextSummary(3, countImportText(previewMode(state).preview, existing, state)), "3 records: 1 new, 1 changed, 1 in another workbook");
  state = send(state, { type: "importPreviewMoved", delta: 1 }, { type: "importRecordToggled" });
  assert.deepEqual(previewMode(state).excluded, []);
  // Reloading keeps that choice, and a word that was not in the file before starts left out.
  state = load(state, "Vocabulary: later\n\nVocabulary: が\n\nVocabulary: new");
  assert.deepEqual(previewMode(state).excluded, [1]);
});
