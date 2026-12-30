/** Correct sessions in a row after which a word may deserve a star, and after which it surely does. */
export const LIKELY_KNOWN_STREAK = 3;
export const WELL_KNOWN_STREAK = 5;

export type StarAdvice = "consider" | "recommend";

/** How strongly a streak of correct first answers speaks for a star, or null while it does not. */
export function starAdvice(correctStreak: number): StarAdvice | null {
  return correctStreak >= WELL_KNOWN_STREAK ? "recommend" : correctStreak >= LIKELY_KNOWN_STREAK ? "consider" : null;
}

/** An Error Count of 0 means the last session went right, so even words tested before streaks were recorded have at least 1. */
export function knownStreak(recorded: number, testCount: number, errorCount: number): number {
  return testCount > 0 && errorCount === 0 ? Math.max(1, recorded) : recorded;
}

/** The streak after a session. The review-soon mark, whether set before or in this session, means the word is not certain yet, so counting starts again. */
export function nextStreak(before: { correctStreak: number; reviewSoon: boolean }, firstAnswerCorrect: boolean, markedNow: boolean): number {
  if (!firstAnswerCorrect) return 0;
  return before.reviewSoon || markedNow ? 1 : before.correctStreak + 1;
}
