import assert from "node:assert/strict";
import test from "node:test";
import type { EntryRow, MetadataAttribute } from "../../src/data/db.js";
import type { ListeningAnswer } from "../../src/domain/listening.js";
import type { Question } from "../../src/domain/questions.js";
import { createPracticeSessionState, practiceReviewSoon, practiceStar, practiceStreak, shownMeaning, shownSentence, updatePracticeSession, wordProgress } from "../../src/state/practice-session.js";
import { meaningQuestion } from "../support/questions.js";

const context = { completedDay: "2026-11-07", workbook: { metadataAttributes: [] } };
const entry = (id: number): EntryRow => ({
  id, workbookId: 1, vocabulary: `word${id}`, meaning: `meaning${id}`, meanings: [`meaning${id}`],
  attributes: {}, tags: [], kanaText: null, createdAt: "", updatedAt: "", testCount: 0,
  errorCount: 2, correctStreak: 0, tier: "yellow", starred: false, reviewSoon: false, lastTested: null, nextTestDeadline: null,
});

function apply(state: ReturnType<typeof createPracticeSessionState>, intent: Parameters<typeof updatePracticeSession>[1]) {
  return updatePracticeSession(state, intent, context);
}

function answer(state: ReturnType<typeof createPracticeSessionState>, value: string) {
  return apply(state, { type: "answerSubmitted", answer: value }).state;
}

/** A question that asks for a word with these sentences. */
function sentenceQuestion(id: number, sentences: string[], translation = "translated"): Question {
  return { entry: entry(id), type: "sentence", sentences: sentences.map((text) => ({ sentence: [{ text, highlight: false }, { text: `word${id}`, highlight: true }], translation })) };
}

/** Goes on to the next question. After a mistake, that takes a look at the answer first. */
function advance(state: ReturnType<typeof createPracticeSessionState>) {
  return apply(apply(state, { type: "answerRevealed" }).state, { type: "continued" }).state;
}

test("Practice Session starts an Initial Round or an explicit empty state", () => {
  const initial = apply(createPracticeSessionState(), { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  assert.equal(initial.phase, "initial");
  assert.equal(initial.current?.entry.id, 1);
  const empty = apply(createPracticeSessionState(), { type: "started", questions: [] }).state;
  assert.equal(empty.phase, "empty");
  assert.equal(empty.current, null);
});

test("Practice Session keeps score in the Initial Round and queues only mistakes", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1), entry(2)].map(meaningQuestion) }).state;
  state = apply(state, { type: "answerSubmitted", answer: "word1" }).state;
  state = apply(state, { type: "continued" }).state;
  state = apply(state, { type: "answerSubmitted", answer: "wrong" }).state;
  state = apply(state, { type: "answerRevealed" }).state;
  const next = apply(state, { type: "continued" });
  assert.equal(next.state.phase, "retry");
  assert.deepEqual(next.state.retryRound.map((item) => item.entry.id), [2]);
  assert.equal(next.state.score, 1);
  assert.deepEqual(next.state.results, [{ entryId: 1, type: "meaning", answers: [true] }, { entryId: 2, type: "meaning", answers: [false] }]);
});

test("Practice Session completes all correct Initial Round answers without a Retry Round", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1), entry(2), entry(3)].map(meaningQuestion) }).state;
  for (let id = 1; id <= 3; id++) {
    assert.equal(state.current?.entry.id, id);
    state = answer(state, `word${id}`);
    state = advance(state);
  }
  assert.equal(state.phase, "saving");
  assert.equal(state.score, 3);
  assert.deepEqual(state.results, [
    { entryId: 1, type: "meaning", answers: [true] }, { entryId: 2, type: "meaning", answers: [true] }, { entryId: 3, type: "meaning", answers: [true] },
  ]);
});

test("Practice Session repeats only the preceding Retry Round mistakes", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1), entry(2)].map(meaningQuestion) }).state;
  state = answer(state, "wrong"); state = advance(state);
  state = answer(state, "wrong"); state = advance(state);
  assert.equal(state.retryNumber, 1);
  assert.deepEqual(state.retryRound.map((item) => item.entry.id), [1, 2]);
  state = answer(state, "word1"); state = advance(state);
  state = answer(state, "wrong"); state = advance(state);
  assert.equal(state.retryNumber, 2);
  assert.deepEqual(state.retryRound.map((item) => item.entry.id), [2]);
  state = answer(state, "word2"); state = advance(state);
  assert.equal(state.phase, "saving");
  assert.equal(state.score, 0);
});

test("Practice Session trims surrounding whitespace but keeps Vocabulary matching exact", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1), entry(2)].map(meaningQuestion) }).state;
  state = answer(state, " \tword1\n");
  assert.equal(state.feedback, "Correct!");
  state = advance(state);
  state = answer(state, "Word2");
  assert.equal(state.feedback, "Incorrect!");
  assert.equal(state.score, 1);
});

test("Practice Session emits one save request after the final Retry Round", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  state = apply(state, { type: "answerSubmitted", answer: "wrong" }).state;
  state = advance(state);
  state = apply(state, { type: "answerSubmitted", answer: "word1" }).state;
  const completed = apply(state, { type: "continued" });
  assert.equal(completed.state.phase, "saving");
  assert.deepEqual(completed.effects, [{ type: "saveRequested", results: [{ entryId: 1, type: "meaning", answers: [false, true] }], completedDay: context.completedDay }]);
});

test("Practice Session preserves completion data across save failure and retry", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  state = apply(state, { type: "answerSubmitted", answer: "word1" }).state;
  const saving = apply(state, { type: "continued" });
  const failed = apply(saving.state, { type: "saveFailed", error: "Database unavailable" }).state;
  const retried = apply(failed, { type: "saveRetried" });
  assert.equal(retried.state.phase, "saving");
  assert.equal(retried.state.completedDay, context.completedDay);
  assert.deepEqual(retried.effects, saving.effects);
  assert.deepEqual(retried.state.results, [{ entryId: 1, type: "meaning", answers: [true] }]);
});

test("Practice Session completes only after persistence succeeds and clears staged results", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  state = answer(state, "word1");
  const saving = apply(state, { type: "continued" });
  const saved = apply(saving.state, { type: "saveSucceeded", entries: [{ ...entry(1), testCount: 1, errorCount: 1, tier: "yellow" }] });
  assert.equal(saved.state.phase, "done");
  assert.deepEqual(saved.state.results, []);
  assert.equal(saved.state.current, null);
});

test("incorrect answer details add the Entry to the next Retry Round only once", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  state = apply(state, { type: "answerSubmitted", answer: "wrong" }).state;
  state = apply(state, { type: "answerRevealed" }).state;
  state = apply(state, { type: "detailRequested" }).state;
  const continued = apply(state, { type: "continued" });
  assert.equal(continued.state.phase, "retry");
  assert.deepEqual(continued.state.retryRound.map((item) => item.entry.id), [1]);
  assert.deepEqual(continued.state.nextRetryRound, []);
});

test("Practice Session rejects edits, retries, and advancement outside their phase", () => {
  let state = createPracticeSessionState();
  assert.equal(apply(state, { type: "answerSubmitted", answer: "anything" }).state, state);
  state = apply(state, { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  const unanswered = state;
  for (const type of ["answerRetried", "answerRevealed", "detailRequested", "detailClosed", "continued"] as const) assert.equal(apply(state, { type }).state, unanswered);
  state = answer(state, "wrong");
  const feedback = state;
  assert.equal(apply(state, { type: "answerSubmitted", answer: "word1" }).state, feedback);
  assert.equal(apply(state, { type: "meaningCycled", meaningCount: 2 }).state, feedback);
});

test("Practice Session goes on after a mistake only once its answer was shown, and then takes no other answer", () => {
  const started = apply(createPracticeSessionState(), { type: "started", questions: [entry(1), entry(2)].map(meaningQuestion) }).state;
  const wrong = answer(started, "wrong");
  assert.equal(wrong.answerShown, false);
  for (const type of ["continued", "detailRequested"] as const) assert.equal(apply(wrong, { type }).state, wrong);
  const shown = apply(wrong, { type: "answerRevealed" }).state;
  assert.equal(shown.answerShown, true);
  for (const type of ["answerRevealed", "answerRetried"] as const) assert.equal(apply(shown, { type }).state, shown);

  const correct = answer(started, "word1");
  assert.equal(correct.answerShown, true);
  for (const answered of [shown, correct]) {
    const detail = apply(answered, { type: "detailRequested" }).state;
    assert.equal(detail.phase, "detail");
    assert.equal(apply(detail, { type: "answerRetried" }).state, detail);
    assert.deepEqual(apply(detail, { type: "detailClosed" }).state, answered);
    for (const from of [answered, detail]) {
      const next = apply(from, { type: "continued" }).state;
      assert.deepEqual([next.phase, next.current?.entry.id, next.feedback, next.answerShown], ["initial", 2, null, false]);
      assert.deepEqual(next.nextRetryRound.map((item) => item.entry.id), answered === shown ? [1] : []);
    }
  }
});

test("Practice Session tells words that were right the first time from corrected ones, and keeps the missed words for the results", () => {
  const words = [entry(1), entry(2), entry(3)];
  let state = apply(createPracticeSessionState(), { type: "started", questions: words.map(meaningQuestion) }).state;
  assert.deepEqual(wordProgress(state), [null, null, null]);
  state = answer(state, "wrong");
  assert.deepEqual(wordProgress(state), ["wrong", null, null]);
  assert.deepEqual(wordProgress(apply(state, { type: "answerRetried" }).state), [null, null, null]);
  state = answer(advance(state), "word2");
  state = answer(advance(state), "word3");
  state = answer(advance(state), "wrong");
  assert.equal(state.phase, "retry");
  assert.deepEqual(wordProgress(state), ["wrong", "right", "right"]);
  state = answer(advance(state), "word1");
  assert.equal(state.retryNumber, 2);
  assert.deepEqual(wordProgress(state), ["corrected", "right", "right"]);
  const saved = apply(advance(state), { type: "saveSucceeded", entries: words.map((word) => ({ ...word, testCount: 1 })) }).state;
  assert.deepEqual(saved.missed.map(({ entry: { id, testCount } }) => [id, testCount]), [[1, 1]]);
  assert.deepEqual(wordProgress(saved), ["wrong", "right", "right"]);
  assert.deepEqual(apply(saved, { type: "started", questions: words.map(meaningQuestion) }).state.missed, []);
});

test("each retry round asks with the word's next sentence, and begins again after the last one", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [sentenceQuestion(1, ["one ", "two "]), sentenceQuestion(2, ["only "]), meaningQuestion(entry(3))] }).state;
  const asked: Array<string | undefined> = [];
  for (let question = 0; question < 9; question++) {
    asked.push(shownSentence(state)?.sentence[0].text);
    state = advance(answer(state, "wrong"));
  }
  assert.deepEqual(asked, ["one ", "only ", undefined, "two ", "only ", undefined, "one ", "only ", undefined]);
  assert.deepEqual(state.results.map(({ entryId, type, answers }) => [entryId, type, answers.length]), [[1, "sentence", 3], [2, "sentence", 3], [3, "meaning", 3]]);
});

test("Tab goes through the meanings below a translated sentence and then hides them", () => {
  const cycle = (question: Question, meaningCount: number, presses: number) => {
    let state = apply(createPracticeSessionState(), { type: "started", questions: [question] }).state;
    return [shownMeaning(state), ...Array.from({ length: presses }, () => shownMeaning(state = apply(state, { type: "meaningCycled", meaningCount }).state))];
  };
  assert.deepEqual(cycle(sentenceQuestion(1, ["one "]), 2, 3), [null, 0, 1, null]);
  assert.deepEqual(cycle(sentenceQuestion(1, ["one "]), 1, 2), [null, 0, null]);
  // Without a translation, a meaning takes its place from the start.
  assert.deepEqual(cycle(sentenceQuestion(1, ["one "], ""), 2, 2), [0, 1, 0]);
  assert.deepEqual(cycle(meaningQuestion(entry(1)), 2, 2), [0, 1, 0]);
  // A picture takes the place of the meaning.
  assert.deepEqual(cycle({ ...meaningQuestion(entry(1)), picture: { language: "EN", word: "word1", file: "word1.jpg" } }, 2, 3), [null, 0, 1, null]);
});

test("an answer that is not counted leaves the question open and changes no result", () => {
  const kana: MetadataAttribute = { key: "kana", presetKey: "kana", role: "optional", label: "Kana", languageCode: null, required: false, visible: false, active: true, displayOrder: 1 };
  const submit = (state: ReturnType<typeof createPracticeSessionState>, value: string) => updatePracticeSession(state, { type: "answerSubmitted", answer: value }, { ...context, workbook: { metadataAttributes: [kana] } }).state;
  for (const question of [meaningQuestion(entry(1)), sentenceQuestion(1, ["one "])]) {
    const started = apply(createPracticeSessionState(), { type: "started", questions: [{ ...question, entry: { ...question.entry, attributes: { kana: "ことば" } } }] }).state;
    const read = submit(started, "ことば");
    assert.match(read.notCounted ?? "", /how it is read/);
    assert.deepEqual({ ...read, notCounted: null }, started);
    assert.deepEqual(apply(read, { type: "answerChanged", answer: "w" }).state, started); // Typing again takes the note away.
    const right = submit(read, "word1");
    assert.deepEqual([right.feedback, right.score, right.notCounted, right.results[0].answers], ["Correct!", 1, null, [true]]);
  }
});

test("Practice Session replaces an incorrect answer without changing accepted history", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  state = answer(state, "wrong");
  const incorrect = state;
  assert.deepEqual(incorrect.results, [{ entryId: 1, type: "meaning", answers: [false] }]);
  state = apply(state, { type: "answerRetried" }).state;
  assert.deepEqual(state.results, []);
  state = answer(state, "word1");
  assert.deepEqual(state.results, [{ entryId: 1, type: "meaning", answers: [true] }]);
});

test("Practice Session cycles meanings in order and resets on each question", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [{ ...entry(1), meanings: ["first", "", "third"] }, entry(2)].map(meaningQuestion) }).state;
  for (const expected of [1, 2, 0, 1]) {
    state = apply(state, { type: "meaningCycled", meaningCount: 3 }).state;
    assert.equal(state.meaningIndex, expected);
  }
  state = answer(state, "word1");
  state = advance(state);
  assert.equal(state.meaningIndex, 0);
  state = apply(state, { type: "cancelled" }).state;
  assert.equal(state.meaningIndex, 0);
});

test("Practice Session cancellation discards staged answers and starts fresh", () => {
  let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  state = answer(state, "wrong");
  assert.notDeepEqual(state.results, []);
  state = apply(state, { type: "cancelled" }).state;
  assert.equal(state.phase, "empty");
  assert.deepEqual(state.results, []);
  state = apply(state, { type: "started", questions: [entry(1)].map(meaningQuestion) }).state;
  assert.equal(state.phase, "initial");
  assert.deepEqual(state.results, []);
});

test("Practice Session terminates every bounded Initial/Retry mistake combination", () => {
  for (let initialMask = 0; initialMask < 8; initialMask++) {
    for (let retryMask = 0; retryMask < 8; retryMask++) {
      let state = apply(createPracticeSessionState(), { type: "started", questions: [entry(1), entry(2), entry(3)].map(meaningQuestion) }).state;
      const initialMistakes: number[] = [];
      for (let id = 1; id <= 3; id++) {
        const wrong = Boolean(initialMask & (1 << (id - 1)));
        if (wrong) initialMistakes.push(id);
        state = answer(state, wrong ? "wrong" : `word${id}`);
        state = advance(state);
      }
      assert.deepEqual(state.retryRound.map((item) => item.entry.id), initialMistakes);
      const remaining: number[] = [];
      for (const id of initialMistakes) {
        const wrong = Boolean(retryMask & (1 << (id - 1)));
        if (wrong) remaining.push(id);
        state = answer(state, wrong ? "wrong" : `word${id}`);
        state = advance(state);
      }
      if (remaining.length) {
        assert.equal(state.phase, "retry");
        assert.deepEqual(state.retryRound.map((item) => item.entry.id), remaining);
      } else {
        assert.equal(state.phase, "saving");
      }
      for (const id of remaining) {
        state = answer(state, `word${id}`);
        state = advance(state);
      }
      assert.equal(state.phase, "saving", `initial mask ${initialMask}, retry mask ${retryMask}`);
      assert.equal(state.score, 3 - initialMistakes.length);
    }
  }
});

test("a star can be toggled only after a correct first answer that clears the errors", () => {
  const start = (errorCount: number, starred = false) => apply(createPracticeSessionState(), { type: "started", questions: [{ ...entry(1), errorCount, starred }, entry(2)].map(meaningQuestion) }).state;
  const toggle = (state: ReturnType<typeof createPracticeSessionState>) => apply(state, { type: "starToggled" }).state;

  const unanswered = start(0);
  assert.equal(toggle(unanswered), unanswered);
  for (const errorCount of [0, 1]) {
    let state = answer(start(errorCount), "word1");
    assert.equal(practiceStar(state), false);
    state = toggle(state);
    assert.equal(practiceStar(state), true);
    assert.deepEqual(state.results, [{ entryId: 1, type: "meaning", answers: [true], starred: true, reviewSoon: false }]);
    state = toggle(apply(state, { type: "detailRequested" }).state);
    assert.equal(state.phase, "detail");
    assert.equal(practiceStar(state), false);
  }
  assert.equal(practiceStar(answer(start(0, true), "word1")), true);

  const streakOf = (values: Partial<EntryRow>) => {
    const state = start(0);
    return practiceStreak(answer({ ...state, current: { ...state.current!, entry: { ...state.current!.entry, ...values } } }, "word1"));
  };
  assert.deepEqual([streakOf({ correctStreak: 2 }), streakOf({ correctStreak: 2, reviewSoon: true })], [3, 1]);

  const tooManyErrors = answer(start(2), "word1");
  assert.equal(toggle(tooManyErrors), tooManyErrors);
  const wrong = answer(start(0), "wrong");
  assert.equal(toggle(wrong), wrong);
  assert.equal(practiceStar(answer(apply(wrong, { type: "answerRetried" }).state, "word1")), false);

  let retry = advance(wrong);
  retry = advance(answer(retry, "word2"));
  assert.equal(retry.phase, "retry");
  retry = answer(retry, "word1");
  assert.equal(toggle(retry), retry);
});

test("a review-soon mark can be toggled after a correct first answer, at any error count, and gives way to a star", () => {
  const start = (errorCount: number, starred = false, reviewSoon = false) => apply(createPracticeSessionState(), { type: "started", questions: [{ ...entry(1), errorCount, starred, reviewSoon }, entry(2)].map(meaningQuestion) }).state;
  const toggle = (state: ReturnType<typeof createPracticeSessionState>, type: "starToggled" | "reviewSoonToggled" = "reviewSoonToggled") => apply(state, { type }).state;

  const unanswered = start(0);
  assert.equal(toggle(unanswered), unanswered);
  for (const errorCount of [0, 1, 2, 3]) {
    // The mark that brought the word here is used up by the answer.
    const correct = answer(start(errorCount, false, true), "word1");
    assert.equal(practiceReviewSoon(correct), false);
    const marked = toggle(correct);
    assert.deepEqual(marked.results, [{ entryId: 1, type: "meaning", answers: [true], reviewSoon: true }]);
    assert.equal(practiceReviewSoon(toggle(apply(marked, { type: "detailRequested" }).state)), false);
  }

  const starred = toggle(toggle(answer(start(0), "word1")), "starToggled");
  assert.deepEqual(starred.results, [{ entryId: 1, type: "meaning", answers: [true], starred: true, reviewSoon: false }]);
  assert.equal(practiceReviewSoon(starred), null);
  assert.equal(toggle(starred), starred);
  assert.equal(practiceReviewSoon(toggle(answer(start(0, true), "word1"), "starToggled")), false);

  const wrong = answer(start(0), "wrong");
  assert.equal(toggle(wrong), wrong);
});

test("a Listening question takes an answer once its word was heard, and shows the word at once", () => {
  const questions = [1, 2, 3].map((id): Question => ({ ...meaningQuestion(entry(id)), type: "listening" }));
  let state = apply(createPracticeSessionState(), { type: "started", questions }).state;
  const choose = (answer: ListeningAnswer) => { state = apply(state, { type: "meaningChosen", answer }).state; return [state.feedback, state.answerShown, state.chosen]; };
  assert.deepEqual(choose(1), [null, false, null]);
  assert.equal(apply(state, { type: "meaningSelected", answer: 2 }).state, state);

  state = apply(state, { type: "wordHeard" }).state;
  state = apply(state, { type: "meaningSelected", answer: 2 }).state;
  assert.deepEqual([state.heard, state.chosen, state.feedback], [true, 2, null]);
  assert.deepEqual(choose(1), ["Correct!", true, 1]);
  assert.equal(practiceStreak(state), 1);
  state = apply(state, { type: "continued" }).state;
  assert.deepEqual([state.heard, state.chosen], [false, null]);

  state = apply(state, { type: "wordHeard" }).state;
  assert.deepEqual(choose(1), ["Incorrect!", true, 1]);
  assert.equal(apply(state, { type: "answerRetried" }).state, state); // There is nothing that could be a typing mistake.
  assert.deepEqual(choose(2), ["Incorrect!", true, 1]);
  state = apply(apply(state, { type: "continued" }).state, { type: "wordHeard" }).state;
  state = apply(state, { type: "meaningSelected", answer: "unknown" }).state;
  assert.deepEqual([state.chosen, state.feedback], ["unknown", null]);
  assert.deepEqual(choose("unknown"), ["Incorrect!", true, "unknown"]);
  state = apply(state, { type: "continued" }).state;
  assert.deepEqual([state.phase, state.retryRound.map((question) => question.entry.id), state.score], ["retry", [2, 3], 1]);
  assert.deepEqual(state.results.map(({ type, answers }) => [type, answers]), [["listening", [true]], ["listening", [false]], ["listening", [false]]]);
});

test("a Listening question that cannot be heard asks for the word by its meaning, for this round only", () => {
  const questions = [1, 2].map((id): Question => ({ ...meaningQuestion(entry(id)), type: "listening" }));
  let state = apply(apply(createPracticeSessionState(), { type: "started", questions }).state, { type: "listeningSkipped" }).state;
  assert.deepEqual([state.current?.type, state.questions.map(({ type }) => type)], ["meaning", ["meaning", "listening"]]);
  assert.equal(apply(state, { type: "listeningSkipped" }).state, state);
  state = advance(answer(state, "wrong"));
  // The second word is missed by ear, so its first answer stays a Listening answer when the retry round asks in another way.
  state = apply(apply(state, { type: "wordHeard" }).state, { type: "meaningChosen", answer: "unknown" }).state;
  assert.equal(apply(state, { type: "listeningSkipped" }).state, state);
  state = advance(answer(advance(state), "word1"));
  state = apply(state, { type: "listeningSkipped" }).state;
  assert.deepEqual([state.current?.type, state.retryRound.map(({ type }) => type), state.questions.map(({ type }) => type)], ["meaning", ["meaning", "meaning"], ["meaning", "listening"]]);
  state = advance(answer(state, "word2"));
  assert.deepEqual([state.phase, state.results], ["saving", [{ entryId: 1, type: "meaning", answers: [false, true] }, { entryId: 2, type: "listening", answers: [false, true] }]]);
});
