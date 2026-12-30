import type { EntryRow, PracticeSessionResult } from "../data/db.js";
import { nextStreak } from "../domain/streak.js";

export type PracticeSessionPhase = "empty" | "initial" | "retry" | "detail" | "saving" | "saveFailed" | "done";

export type PracticeSessionState = {
  phase: PracticeSessionPhase;
  candidates: EntryRow[];
  index: number;
  retryRound: EntryRow[];
  nextRetryRound: EntryRow[];
  retryNumber: number;
  currentEntry: EntryRow | null;
  meaningIndex: number;
  detailSourcePhase: "initial" | "retry";
  score: number;
  feedback: string | null;
  results: PracticeSessionResult[];
  completedDay: string | null;
  error: string | null;
};

export type PracticeSessionIntent =
  | { type: "started"; candidates: EntryRow[] }
  | { type: "cancelled" }
  | { type: "meaningCycled"; meaningCount: number }
  | { type: "answerChanged"; answer: string }
  | { type: "answerSubmitted"; answer: string }
  | { type: "answerRetried" }
  | { type: "detailRequested" }
  | { type: "detailContinued" }
  | { type: "starToggled" }
  | { type: "reviewSoonToggled" }
  | { type: "retryAdvanced" }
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
};

export function createPracticeSessionState(): PracticeSessionState {
  return {
    phase: "empty",
    candidates: [],
    index: 0,
    retryRound: [],
    nextRetryRound: [],
    retryNumber: 1,
    currentEntry: null,
    meaningIndex: 0,
    detailSourcePhase: "initial",
    score: 0,
    feedback: null,
    results: [],
    completedDay: null,
    error: null,
  };
}

function firstAnswerCorrect(state: Omit<PracticeSessionState, "phase"> & { phase: string }): boolean {
  const round = state.phase === "detail" ? state.detailSourcePhase : state.phase;
  return round === "initial" && state.feedback === "Correct!";
}

/** Whether the current entry is starred, or null while it cannot be. Only a correct first answer that clears its errors qualifies. */
export function practiceStar(state: Omit<PracticeSessionState, "phase"> & { phase: string }): boolean | null {
  const entry = state.currentEntry;
  if (!entry || !firstAnswerCorrect(state) || entry.errorCount > 1) return null;
  return state.results.find((result) => result.entryId === entry.id)?.starred ?? entry.starred;
}

/** The current entry's correct sessions in a row, counting this one once it is answered. */
export function practiceStreak(state: Pick<PracticeSessionState, "currentEntry" | "results">): number {
  const entry = state.currentEntry;
  if (!entry) return 0;
  const result = state.results.find((item) => item.entryId === entry.id);
  return result ? nextStreak(entry, result.answers[0], result.reviewSoon === true) : entry.correctStreak;
}

/** Whether the current entry is marked for review soon, or null while it cannot be. A correct first answer qualifies unless the entry is starred. */
export function practiceReviewSoon(state: Omit<PracticeSessionState, "phase"> & { phase: string }): boolean | null {
  const entry = state.currentEntry;
  if (!entry || !firstAnswerCorrect(state) || practiceStar(state)) return null;
  return state.results.find((result) => result.entryId === entry.id)?.reviewSoon ?? false;
}

function requestSave(state: PracticeSessionState, completedDay: string): PracticeSessionTransition {
  return {
    state: { ...state, phase: "saving", completedDay, currentEntry: null, meaningIndex: 0, feedback: null, error: null },
    effects: [{ type: "saveRequested", results: state.results, completedDay }],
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
        phase: intent.candidates.length ? "initial" : "empty",
        candidates: intent.candidates,
        currentEntry: intent.candidates[0] ?? null,
      },
      effects: [],
    };
  }

  if (intent.type === "cancelled") return { state: createPracticeSessionState(), effects: [] };

  if (intent.type === "meaningCycled") {
    if ((state.phase !== "initial" && state.phase !== "retry") || state.feedback !== null || !state.currentEntry || intent.meaningCount < 2) return { state, effects: [] };
    return { state: { ...state, meaningIndex: (state.meaningIndex + 1) % intent.meaningCount }, effects: [] };
  }

  if (intent.type === "answerChanged") {
    if ((state.phase !== "initial" && state.phase !== "retry") || state.feedback) return { state, effects: [] };
    return { state: { ...state, error: null }, effects: [] };
  }

  if (intent.type === "answerSubmitted") {
    if ((state.phase !== "initial" && state.phase !== "retry") || state.feedback || !state.currentEntry) return { state, effects: [] };
    const isCorrect = intent.answer.trim() === state.currentEntry.vocabulary;
    const existing = state.results.find((result) => result.entryId === state.currentEntry!.id);
    const result = { entryId: state.currentEntry.id, answers: [...(existing?.answers ?? []), isCorrect] };
    const results = existing ? state.results.map((item) => item.entryId === result.entryId ? result : item) : [...state.results, result];
    return {
      state: { ...state, results, feedback: isCorrect ? "Correct!" : "Incorrect!", score: state.score + (state.phase === "initial" && isCorrect ? 1 : 0) },
      effects: [],
    };
  }

  if (intent.type === "answerRetried") {
    if ((state.phase !== "initial" && state.phase !== "retry") || state.feedback !== "Incorrect!" || !state.currentEntry) return { state, effects: [] };
    const results = state.results.flatMap((result) => {
      if (result.entryId !== state.currentEntry!.id) return [result];
      const answers = result.answers.slice(0, -1);
      return answers.length ? [{ ...result, answers }] : [];
    });
    return { state: { ...state, results, feedback: null }, effects: [] };
  }

  if (intent.type === "detailRequested") {
    if ((state.phase !== "initial" && state.phase !== "retry") || state.feedback === null || !state.currentEntry) return { state, effects: [] };
    return { state: { ...state, phase: "detail", detailSourcePhase: state.phase }, effects: [] };
  }

  if (intent.type === "starToggled") {
    const starred = practiceStar(state);
    if (starred === null) return { state, effects: [] };
    // Staged with the answers, so cancelling the session discards it too.
    return { state: { ...state, results: state.results.map((result) => result.entryId === state.currentEntry!.id ? { ...result, starred: !starred, reviewSoon: false } : result) }, effects: [] };
  }

  if (intent.type === "reviewSoonToggled") {
    const reviewSoon = practiceReviewSoon(state);
    if (reviewSoon === null) return { state, effects: [] };
    return { state: { ...state, results: state.results.map((result) => result.entryId === state.currentEntry!.id ? { ...result, reviewSoon: !reviewSoon } : result) }, effects: [] };
  }

  if (intent.type === "saveRetried") {
    return state.phase === "saveFailed" ? requestSave(state, state.completedDay ?? context.completedDay) : { state, effects: [] };
  }

  if (intent.type === "saveFailed") {
    return state.phase === "saving" ? { state: { ...state, phase: "saveFailed", error: intent.error }, effects: [] } : { state, effects: [] };
  }

  if (intent.type === "saveSucceeded") {
    return state.phase === "saving"
      ? { state: { ...state, phase: "done", candidates: intent.entries, results: [], retryRound: [], nextRetryRound: [], currentEntry: null, feedback: null, error: null }, effects: [] }
      : { state, effects: [] };
  }

  if (intent.type === "detailContinued" || intent.type === "retryAdvanced") {
    if (!state.currentEntry) return { state, effects: [] };
    const fromDetail = intent.type === "detailContinued";
    if (fromDetail ? state.phase !== "detail" : ((state.phase !== "initial" && state.phase !== "retry") || state.feedback !== "Correct!")) return { state, effects: [] };
    const source = fromDetail ? state.detailSourcePhase : state.phase === "retry" ? "retry" : "initial";
    const incorrect = fromDetail && state.feedback !== "Correct!";
    const queued = incorrect ? [...state.nextRetryRound, state.currentEntry] : state.nextRetryRound;
    const round = source === "initial" ? state.candidates : state.retryRound;
    const nextIndex = state.index + 1;
    if (nextIndex < round.length) {
      return { state: { ...state, phase: source, index: nextIndex, nextRetryRound: queued, currentEntry: round[nextIndex], feedback: null, meaningIndex: 0 }, effects: [] };
    }
    if (queued.length) {
      return {
        state: { ...state, phase: "retry", retryRound: queued, nextRetryRound: [], index: 0, retryNumber: source === "retry" ? state.retryNumber + 1 : 1, currentEntry: queued[0], feedback: null, meaningIndex: 0 },
        effects: [],
      };
    }
    return requestSave(state, context.completedDay);
  }

  return { state, effects: [] };
}
