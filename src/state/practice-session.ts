import type { EntryRow, PracticeSessionResult, WorkbookRow } from "../data/db.js";
import { checkAnswer } from "../domain/answer-check.js";
import type { ListeningAnswer } from "../domain/listening.js";
import type { Question } from "../domain/questions.js";
import { nextStreak } from "../domain/streak.js";
import type { ExampleSentence } from "../domain/styled-text.js";

export type PracticeSessionPhase = "empty" | "initial" | "retry" | "detail" | "saving" | "saveFailed" | "done";

export type PracticeSessionState = {
  phase: PracticeSessionPhase;
  questions: Question[];
  index: number;
  retryRound: Question[];
  nextRetryRound: Question[];
  /** The retry round, or 0 in the first round. */
  retryNumber: number;
  current: Question | null;
  /** How often the meaning was changed. Read `shownMeaning` to know which one is on the page. */
  meaningIndex: number;
  detailSourcePhase: "initial" | "retry";
  score: number;
  feedback: string | null;
  /** Why the last answer was not counted, until the next one is typed. */
  notCounted: string | null;
  /** The word is on the page: at once after a right answer, and on request after a wrong one. A Listening question always shows it at once. */
  answerShown: boolean;
  /** The word of a Listening question was heard, so its meanings are on the page. */
  heard: boolean;
  /** The selected answer of a Listening question, if there is one, and then the given one. */
  chosen: ListeningAnswer | null;
  results: PracticeSessionResult[];
  completedDay: string | null;
  /** Once the results are saved, the questions that were wrong the first time. */
  missed: Question[];
  error: string | null;
};

export type PracticeSessionIntent =
  | { type: "started"; questions: Question[] }
  | { type: "cancelled" }
  | { type: "meaningCycled"; meaningCount: number }
  | { type: "answerChanged"; answer: string }
  | { type: "answerSubmitted"; answer: string }
  | { type: "answerRetried" }
  | { type: "answerRevealed" }
  | { type: "wordHeard" }
  | { type: "meaningSelected"; answer: ListeningAnswer }
  | { type: "meaningChosen"; answer: ListeningAnswer }
  | { type: "listeningSkipped" }
  | { type: "detailRequested" }
  | { type: "detailClosed" }
  | { type: "continued" }
  | { type: "starToggled" }
  | { type: "reviewSoonToggled" }
  | { type: "saveRetried" }
  | { type: "saveSucceeded"; entries: EntryRow[] }
  | { type: "saveFailed"; error: string };

export type PracticeSessionEffect = {
  type: "saveRequested";
  results: PracticeSessionResult[];
  completedDay: string;
};

export type PracticeSessionTransition = {
  state: PracticeSessionState;
  effects: PracticeSessionEffect[];
};

export type PracticeSessionContext = {
  completedDay: string;
  workbook: Pick<WorkbookRow, "metadataAttributes">;
};

/** What every question starts with. */
const NEW_QUESTION = { meaningIndex: 0, feedback: null, notCounted: null, answerShown: false, heard: false, chosen: null };

export function createPracticeSessionState(): PracticeSessionState {
  return {
    phase: "empty",
    questions: [],
    index: 0,
    retryRound: [],
    nextRetryRound: [],
    retryNumber: 0,
    current: null,
    ...NEW_QUESTION,
    detailSourcePhase: "initial",
    score: 0,
    results: [],
    completedDay: null,
    missed: [],
    error: null,
  };
}

/** The sentence of a Sentence question, or null when the question is a meaning. Each retry round shows the word's next sentence. */
export function shownSentence({ current, retryNumber }: Pick<PracticeSessionState, "current" | "retryNumber">): ExampleSentence | null {
  return current?.sentences.length ? current.sentences[retryNumber % current.sentences.length] : null;
}

/** Whether the question can be answered without a meaning, which Tab shows then: a sentence with its translation, or a picture. */
export function startsWithoutMeaning(state: Pick<PracticeSessionState, "current" | "retryNumber">): boolean {
  return Boolean(shownSentence(state)?.translation || state.current?.picture);
}

/** The position of the meaning on the page, or null while there is none. */
export function shownMeaning(state: Pick<PracticeSessionState, "current" | "retryNumber" | "meaningIndex">): number | null {
  if (!startsWithoutMeaning(state)) return state.meaningIndex;
  return state.meaningIndex ? state.meaningIndex - 1 : null;
}

function firstAnswerCorrect(state: Omit<PracticeSessionState, "phase"> & { phase: string }): boolean {
  const round = state.phase === "detail" ? state.detailSourcePhase : state.phase;
  return round === "initial" && state.feedback === "Correct!";
}

/** Whether the current entry is starred, or null while it cannot be. Only a correct first answer that clears its errors qualifies. */
export function practiceStar(state: Omit<PracticeSessionState, "phase"> & { phase: string }): boolean | null {
  const entry = state.current?.entry;
  if (!entry || !firstAnswerCorrect(state) || entry.errorCount > 1) return null;
  return state.results.find((result) => result.entryId === entry.id)?.starred ?? entry.starred;
}

/** The current entry's correct sessions in a row, counting this one once it is answered. */
export function practiceStreak(state: Pick<PracticeSessionState, "current" | "results">): number {
  const entry = state.current?.entry;
  if (!entry) return 0;
  const result = state.results.find((item) => item.entryId === entry.id);
  return result ? nextStreak(entry, result.answers[0], result.reviewSoon === true) : entry.correctStreak;
}

/** Whether the current entry is marked for review soon, or null while it cannot be. A correct first answer qualifies unless the entry is starred. */
export function practiceReviewSoon(state: Omit<PracticeSessionState, "phase"> & { phase: string }): boolean | null {
  const entry = state.current?.entry;
  if (!entry || !firstAnswerCorrect(state) || practiceStar(state)) return null;
  return state.results.find((result) => result.entryId === entry.id)?.reviewSoon ?? false;
}

/** How a word went so far: right the first time, wrong and then right in a retry round, or still wrong. */
export type WordProgress = "right" | "corrected" | "wrong";

/** The progress of each word, or null for the words that have no answer yet. Once the test is over, only the first answers count, so a corrected word is wrong again. */
export function wordProgress(state: Pick<PracticeSessionState, "questions" | "results" | "missed"> & { phase: string }): Array<WordProgress | null> {
  if (state.phase === "done") return state.questions.map((question) => state.missed.includes(question) ? "wrong" : "right");
  const progress = new Map(state.results.map(({ entryId, answers }): [number, WordProgress] => [entryId, answers[0] ? "right" : answers.at(-1) ? "corrected" : "wrong"]));
  return state.questions.map(({ entry }) => progress.get(entry.id) ?? null);
}

function requestSave(state: PracticeSessionState, completedDay: string): PracticeSessionTransition {
  return {
    state: { ...state, ...NEW_QUESTION, phase: "saving", completedDay, current: null, error: null },
    effects: [{ type: "saveRequested", results: state.results, completedDay }],
  };
}

function answerQuestion(state: PracticeSessionState, { entry, type }: Question, right: boolean): PracticeSessionState {
  const existing = state.results.find((result) => result.entryId === entry.id);
  // The first answer is the one that counts for a type, and a retry round can ask in another one.
  const result = { entryId: entry.id, type: existing?.type ?? type, answers: [...(existing?.answers ?? []), right] };
  return {
    ...state, results: existing ? state.results.map((item) => item === existing ? result : item) : [...state.results, result],
    feedback: right ? "Correct!" : "Incorrect!", notCounted: null, answerShown: right, score: state.score + (state.phase === "initial" && right ? 1 : 0),
  };
}

export function updatePracticeSession(
  state: PracticeSessionState,
  intent: PracticeSessionIntent,
  context: PracticeSessionContext,
): PracticeSessionTransition {
  if (intent.type === "started") {
    return {
      state: {
        ...createPracticeSessionState(),
        phase: intent.questions.length ? "initial" : "empty",
        questions: intent.questions,
        current: intent.questions[0] ?? null,
      },
      effects: [],
    };
  }

  if (intent.type === "cancelled") return { state: createPracticeSessionState(), effects: [] };

  const onQuestion = state.phase === "initial" || state.phase === "retry";

  if (intent.type === "meaningCycled") {
    const steps = intent.meaningCount + (startsWithoutMeaning(state) ? 1 : 0);
    if (!onQuestion || state.feedback !== null || !state.current || steps < 2) return { state, effects: [] };
    return { state: { ...state, meaningIndex: (state.meaningIndex + 1) % steps }, effects: [] };
  }

  if (intent.type === "answerChanged") {
    if (!onQuestion || state.feedback) return { state, effects: [] };
    return { state: { ...state, notCounted: null, error: null }, effects: [] };
  }

  if (intent.type === "answerSubmitted") {
    if (!onQuestion || state.feedback || !state.current) return { state, effects: [] };
    const { right, notCounted } = checkAnswer(intent.answer, { ...context, entry: state.current.entry, sentence: shownSentence(state)?.sentence ?? null });
    return { state: notCounted ? { ...state, notCounted } : answerQuestion(state, state.current, right), effects: [] };
  }

  const isListening = onQuestion && !state.feedback && state.current?.type === "listening";

  if (intent.type === "wordHeard") return { state: isListening ? { ...state, heard: true } : state, effects: [] };

  if (intent.type === "meaningSelected") return { state: isListening && state.heard ? { ...state, chosen: intent.answer } : state, effects: [] };

  if (intent.type === "meaningChosen") {
    if (!isListening || !state.heard) return { state, effects: [] };
    return { state: { ...answerQuestion(state, state.current!, intent.answer === state.current!.entry.id), answerShown: true, chosen: intent.answer }, effects: [] };
  }

  if (intent.type === "listeningSkipped") {
    if (!isListening) return { state, effects: [] };
    // The word is then asked by its meaning, and its answer counts for Meaning, so it keeps its turn for Listening.
    const current: Question = { ...state.current!, type: "meaning" };
    const replaced = (round: Question[]): Question[] => round.map((question) => question === state.current ? current : question);
    return { state: { ...state, ...NEW_QUESTION, current, ...(state.phase === "retry" ? { retryRound: replaced(state.retryRound) } : { questions: replaced(state.questions) }) }, effects: [] };
  }

  if (intent.type === "answerRetried") {
    if (!onQuestion || state.feedback !== "Incorrect!" || state.answerShown || !state.current) return { state, effects: [] };
    const results = state.results.flatMap((result) => {
      if (result.entryId !== state.current!.entry.id) return [result];
      const answers = result.answers.slice(0, -1);
      return answers.length ? [{ ...result, answers }] : [];
    });
    return { state: { ...state, results, feedback: null }, effects: [] };
  }

  if (intent.type === "answerRevealed") {
    if (!onQuestion || state.feedback === null || state.answerShown) return { state, effects: [] };
    return { state: { ...state, answerShown: true }, effects: [] };
  }

  if (intent.type === "detailRequested") {
    if ((state.phase !== "initial" && state.phase !== "retry") || !state.answerShown) return { state, effects: [] };
    return { state: { ...state, phase: "detail", detailSourcePhase: state.phase }, effects: [] };
  }

  if (intent.type === "detailClosed") {
    return state.phase === "detail" ? { state: { ...state, phase: state.detailSourcePhase }, effects: [] } : { state, effects: [] };
  }

  if (intent.type === "starToggled") {
    const starred = practiceStar(state);
    if (starred === null) return { state, effects: [] };
    // Staged with the answers, so cancelling the session discards it too.
    return { state: { ...state, results: state.results.map((result) => result.entryId === state.current!.entry.id ? { ...result, starred: !starred, reviewSoon: false } : result) }, effects: [] };
  }

  if (intent.type === "reviewSoonToggled") {
    const reviewSoon = practiceReviewSoon(state);
    if (reviewSoon === null) return { state, effects: [] };
    return { state: { ...state, results: state.results.map((result) => result.entryId === state.current!.entry.id ? { ...result, reviewSoon: !reviewSoon } : result) }, effects: [] };
  }

  if (intent.type === "saveRetried") {
    return state.phase === "saveFailed" ? requestSave(state, state.completedDay ?? context.completedDay) : { state, effects: [] };
  }

  if (intent.type === "saveFailed") {
    return state.phase === "saving" ? { state: { ...state, phase: "saveFailed", error: intent.error }, effects: [] } : { state, effects: [] };
  }

  if (intent.type === "saveSucceeded") {
    if (state.phase !== "saving") return { state, effects: [] };
    const saved = new Map(intent.entries.map((entry) => [entry.id, entry]));
    const questions = state.questions.map((question) => ({ ...question, entry: saved.get(question.entry.id) ?? question.entry }));
    const missed = questions.filter(({ entry }) => state.results.some((result) => result.entryId === entry.id && !result.answers[0]));
    return { state: { ...state, phase: "done", questions, missed, results: [], retryRound: [], nextRetryRound: [], current: null, feedback: null, error: null }, effects: [] };
  }

  if (intent.type === "continued") {
    if (!state.current || !state.answerShown) return { state, effects: [] };
    const source = (state.phase === "detail" ? state.detailSourcePhase : state.phase) === "retry" ? "retry" : "initial";
    const queued = state.feedback === "Correct!" ? state.nextRetryRound : [...state.nextRetryRound, state.current];
    const round = source === "initial" ? state.questions : state.retryRound;
    const nextIndex = state.index + 1;
    if (nextIndex < round.length) {
      return { state: { ...state, ...NEW_QUESTION, phase: source, index: nextIndex, nextRetryRound: queued, current: round[nextIndex] }, effects: [] };
    }
    if (queued.length) {
      return {
        state: { ...state, ...NEW_QUESTION, phase: "retry", retryRound: queued, nextRetryRound: [], index: 0, retryNumber: state.retryNumber + 1, current: queued[0] },
        effects: [],
      };
    }
    return requestSave(state, context.completedDay);
  }

  return { state, effects: [] };
}
