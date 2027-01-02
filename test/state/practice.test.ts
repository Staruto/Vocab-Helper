import assert from "node:assert/strict";
import test from "node:test";
import type { EntryRow, WorkbookRow } from "../../src/data/db.js";
import { createOrchestrationController, runTransitionEffects } from "../../src/state/ink-orchestration.js";
import { createInitialState, update } from "../../src/state/orchestration.js";
import type { Intent, OrchestrationCapabilities } from "../../src/state/orchestration.js";
import { textActionFromRawInput } from "../../src/ui/components/text-input.js";
import { meaningQuestion } from "../support/questions.js";

const workbook: WorkbookRow = {
  id: 1, name: "Practice", wordCount: 0, createdAt: "",
  vocabularyLabel: "Vocabulary", vocabularyLanguageCode: null,
  vocabularyKind: "non_language", importFilePath: null, importDefaults: { source: "file", preserveTestData: true }, listOrder: "add_asc", dailyGoal: null, todayPracticeCount: 0, longerWaits: true, testSettings: { mode: "learn", types: ["meaning"], words: 15 },
  meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }],
  metadataAttributes: [],
};
function entry(id: number): EntryRow {
  return {
    id, workbookId: 1, vocabulary: `word${id}`, meaning: `meaning${id}`,
    meanings: [`meaning${id}`], attributes: {}, tags: [], kanaText: null,
    createdAt: "", updatedAt: "", testCount: 0, errorCount: 2,
    tier: "yellow", correctStreak: 0, starred: false, reviewSoon: false, lastTested: null, nextTestDeadline: null,
  };
}
const unexpected = (): never => { throw new Error("Unexpected capability call"); };

function session(count: number, sessionWorkbook = workbook) {
  const entries = Array.from({ length: count }, (_, i) => entry(i + 1));
  let saves = 0;
  const records: Array<{ id: number; correct: boolean; decreaseError: boolean }> = [];
  const capabilities: OrchestrationCapabilities = {
    list: { saveOrder: unexpected },
    reads: { listEntries: unexpected, getEntry: unexpected, listTagTypes: unexpected, getWorkbook: unexpected, listOtherWorkbooks: unexpected, listOtherWords: unexpected },
    clipboard: { write: unexpected },
    export: { saveFile: unexpected },
    writes: { addEntry: unexpected, updateEntry: unexpected, deleteEntry: unexpected },
    import: { readLabeledTextFile: unexpected, importEntries: unexpected, readWorkbookImportPath: unexpected, saveWorkbookImportPath: unexpected },
    practice: {
      selectPracticeQuestions: (workbookId, { words }) => {
        assert.equal(workbookId, workbook.id);
        return entries.slice(0, words).map(meaningQuestion);
      },
      completePracticeSession: (_workbookId, results, completedDay) => {
        saves++;
        return results.map(({ entryId: id, answers }) => {
          const index = entries.findIndex((item) => item.id === id);
          let current = entries[index];
          for (const [attempt, correct] of answers.entries()) {
            const decreaseError = attempt === 0;
            records.push({ id, correct, decreaseError });
            current = { ...current, testCount: current.testCount + 1,
              errorCount: correct ? Math.max(0, current.errorCount - (decreaseError ? 1 : 0)) : Math.min(3, current.errorCount + 1) };
          }
          entries[index] = { ...current, lastTested: completedDay };
          return entries[index];
        });
      },
    },
  };
  let state = createInitialState(sessionWorkbook);
  async function dispatch(intent: Intent) {
    const transition = update(state, intent);
    state = transition.state;
    const results = await runTransitionEffects(transition.effects, state, capabilities);
    for (const result of results) await dispatch(result);
  }
  return {
    get state() { return state; },
    records, entries, capabilities, dispatch,
    get saves() { return saves; },
    async start() { await dispatch({ type: "practiceQuestionsRequested", workbookId: 1, settings: { mode: "learn", types: ["meaning"], words: count } }); },
    async answer(value: string) {
      await dispatch({ type: "practiceAnswerSubmitted", answer: value });
    },
    async continue() {
      await dispatch({ type: "practiceAnswerRevealed" });
      await dispatch({ type: "practiceContinued" });
    },
  };
}

test("candidate loading ignores older results, including after cancellation", () => {
  const intent: Intent = { type: "practiceQuestionsRequested", workbookId: 1, settings: { mode: "learn", types: ["meaning"], words: 1 } };
  const first = update(createInitialState(workbook), intent).state;
  const second = update(first, intent).state;
  const result: Intent = { type: "practiceStarted", questions: [entry(1)].map(meaningQuestion), requestId: first.practice.requestId };
  assert.equal(update(second, result).state, second);
  assert.equal(update(second, { type: "practiceQuestionsFailed", requestId: first.practice.requestId, error: "old" }).state, second);
  const cancelled = update(first, { type: "practiceCancelled" }).state;
  assert.equal(update(cancelled, result).state, cancelled);
});

test("a save failure preserves results and completion day for retry after midnight", async (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 25, 23, 59) });
  const s = session(1);
  const save = s.capabilities.practice.completePracticeSession;
  s.capabilities.practice.completePracticeSession = () => { throw new Error("Database unavailable"); };
  await s.start();
  await s.answer("word1");
  await s.continue();
  assert.equal(s.state.practice.phase, "saveFailed");
  assert.equal(s.state.practice.error, "Database unavailable");
  assert.equal(s.entries[0].testCount, 0);
  const completedDay = s.state.practice.completedDay;
  const results = s.state.practice.results;
  assert.equal(completedDay, "2026-10-25");
  t.mock.timers.tick(120_000);
  s.capabilities.practice.completePracticeSession = (id, savedResults, day) => {
    assert.equal(day, completedDay);
    assert.equal(savedResults, results);
    return save(id, savedResults, day);
  };
  await s.dispatch({ type: "practiceSaveRetried" });
  assert.equal(s.state.practice.phase, "done");
  assert.equal(s.saves, 1);
  assert.equal(s.entries[0].testCount, 1);
});

test("candidate failures become typed visible error state", async () => {
  const s = session(1);
  s.capabilities.practice.selectPracticeQuestions = () => { throw new Error("Could not select entries"); };
  await s.start();
  assert.equal(s.state.practice.phase, "empty");
  assert.equal(s.state.practice.error, "Could not select entries");
  assert.equal(s.records.length, 0);
});

test("the screen controller saves once for rapid repeated input", async () => {
  const s = session(1);
  const controller = createOrchestrationController(createInitialState(workbook), s.capabilities, () => {});
  await controller.dispatch({ type: "practiceStarted", questions: s.entries.map(meaningQuestion) });
  await controller.dispatch({ type: "practiceAnswerSubmitted", answer: "word1" });
  await controller.dispatch({ type: "practiceAnswerSubmitted", answer: "wrong" });
  assert.equal(controller.getState().practice.score, 1);
  assert.equal(s.saves, 0);
  const saving = controller.dispatch({ type: "practiceContinued" });
  assert.equal(controller.getState().practice.phase, "saving");
  await controller.dispatch({ type: "practiceContinued" });
  await saving;
  assert.equal(controller.getState().practice.phase, "done");
  assert.equal(s.saves, 1);
  controller.dispose();
});

test("practice loading and saving stay internal while results and failures remain visible", async () => {
  const s = session(1);
  const visible: string[] = [];
  const controller = createOrchestrationController(createInitialState(workbook), s.capabilities, (state) => {
    visible.push(state.practice.phase);
  });
  const loading = controller.dispatch({ type: "practiceQuestionsRequested", workbookId: 1, settings: { mode: "learn", types: ["meaning"], words: 1 } });
  assert.equal(controller.getState().practice.phase, "loading");
  assert.equal(visible.length, 0);
  await loading;
  assert.deepEqual(visible, ["initial"]);
  await controller.dispatch({ type: "practiceAnswerSubmitted", answer: "word1" });
  s.capabilities.practice.completePracticeSession = () => { throw new Error("Save failed"); };
  const saving = controller.dispatch({ type: "practiceContinued" });
  assert.equal(controller.getState().practice.phase, "saving");
  assert.equal(visible.at(-1), "initial");
  await saving;
  assert.equal(visible.at(-1), "saveFailed");
  s.capabilities.practice.completePracticeSession = () => s.entries;
  await controller.dispatch({ type: "practiceSaveRetried" });
  assert.equal(visible.at(-1), "done");
  assert.ok(!visible.includes("loading") && !visible.includes("saving"));
  controller.dispose();
});

test("disposed controllers suppress late state notifications and further effects", async () => {
  const s = session(1);
  let notifications = 0;
  const controller = createOrchestrationController(createInitialState(workbook), s.capabilities, () => { notifications++; });
  await controller.dispatch({ type: "practiceStarted", questions: s.entries.map(meaningQuestion) });
  await controller.dispatch({ type: "practiceAnswerSubmitted", answer: "word1" });
  const saving = controller.dispatch({ type: "practiceContinued" });
  controller.dispose();
  const before = notifications;
  await saving;
  await controller.dispatch({ type: "practiceSaveRetried" });
  assert.equal(notifications, before);
  assert.equal(s.saves, 1);
});

test("Tab and Shift+Tab never edit the practice answer or caret", () => {
  for (const input of ["\t", "\x1b[Z"]) {
    assert.equal(textActionFromRawInput(input), null);
  }
});
