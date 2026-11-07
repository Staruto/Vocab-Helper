import assert from "node:assert/strict";
import test from "node:test";
import type { EntryRow } from "./db.js";
import { createPracticeSessionState, updatePracticeSession } from "./practice-session.js";

const context = { completedDay: "2026-11-07" };
const entry = (id: number): EntryRow => ({
  id, workbookId: 1, vocabulary: `word${id}`, meaning: `meaning${id}`, meanings: [`meaning${id}`],
  attributes: {}, tags: [], kanaText: null, createdAt: "", updatedAt: "", testCount: 0,
  errorCount: 2, tier: "yellow", lastTested: null, nextTestDeadline: null,
});

function apply(state: ReturnType<typeof createPracticeSessionState>, intent: Parameters<typeof updatePracticeSession>[1]) {
  return updatePracticeSession(state, intent, context);
}

test("Practice Session starts an Initial Round or an explicit empty state", () => {
  const initial = apply(createPracticeSessionState(), { type: "started", candidates: [entry(1)] }).state;
  assert.equal(initial.phase, "initial");
  assert.equal(initial.currentEntry?.id, 1);
  const empty = apply(createPracticeSessionState(), { type: "started", candidates: [] }).state;
  assert.equal(empty.phase, "empty");
  assert.equal(empty.currentEntry, null);
});

test("Practice Session keeps score in the Initial Round and queues only mistakes", () => {
  let state = apply(createPracticeSessionState(), { type: "started", candidates: [entry(1), entry(2)] }).state;
  state = apply(state, { type: "answerSubmitted", answer: "word1" }).state;
  state = apply(state, { type: "retryAdvanced" }).state;
  state = apply(state, { type: "answerSubmitted", answer: "wrong" }).state;
  state = apply(state, { type: "detailRequested" }).state;
  const next = apply(state, { type: "detailContinued" });
  assert.equal(next.state.phase, "retry");
  assert.deepEqual(next.state.retryRound.map((item) => item.id), [2]);
  assert.equal(next.state.score, 1);
  assert.deepEqual(next.state.results, [{ entryId: 1, answers: [true] }, { entryId: 2, answers: [false] }]);
});

test("Practice Session emits one save request after the final Retry Round", () => {
  let state = apply(createPracticeSessionState(), { type: "started", candidates: [entry(1)] }).state;
  state = apply(state, { type: "answerSubmitted", answer: "wrong" }).state;
  state = apply(state, { type: "detailRequested" }).state;
  state = apply(state, { type: "detailContinued" }).state;
  state = apply(state, { type: "answerSubmitted", answer: "word1" }).state;
  const completed = apply(state, { type: "retryAdvanced" });
  assert.equal(completed.state.phase, "saving");
  assert.deepEqual(completed.effects, [{ type: "saveRequested", results: [{ entryId: 1, answers: [false, true] }], completedDay: context.completedDay }]);
});

test("Practice Session preserves completion data across save failure and retry", () => {
  let state = apply(createPracticeSessionState(), { type: "started", candidates: [entry(1)] }).state;
  state = apply(state, { type: "answerSubmitted", answer: "word1" }).state;
  const saving = apply(state, { type: "retryAdvanced" });
  const failed = apply(saving.state, { type: "saveFailed", error: "Database unavailable" }).state;
  const retried = apply(failed, { type: "saveRetried" });
  assert.equal(retried.state.phase, "saving");
  assert.equal(retried.state.completedDay, context.completedDay);
  assert.deepEqual(retried.effects, saving.effects);
  assert.deepEqual(retried.state.results, [{ entryId: 1, answers: [true] }]);
});

test("incorrect answer details add the Entry to the next Retry Round only once", () => {
  let state = apply(createPracticeSessionState(), { type: "started", candidates: [entry(1)] }).state;
  state = apply(state, { type: "answerSubmitted", answer: "wrong" }).state;
  state = apply(state, { type: "detailRequested" }).state;
  const continued = apply(state, { type: "detailContinued" });
  assert.equal(continued.state.phase, "retry");
  assert.deepEqual(continued.state.retryRound.map((item) => item.id), [1]);
  assert.deepEqual(continued.state.nextRetryRound, []);
});
