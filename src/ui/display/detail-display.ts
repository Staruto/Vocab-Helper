import type { EntryRow } from "../../data/db.js";
import { starAdvice } from "../../domain/streak.js";

/** What a streak of correct answers says about starring the word, or an empty text. */
export function starAdviceText({ correctStreak, starred }: Pick<EntryRow, "correctStreak" | "starred">, longerWaits: boolean): string {
  const advice = starred ? null : starAdvice(correctStreak);
  if (!advice) return "";
  if (advice === "consider") return "consider a star";
  // With longer waits, a well-known word already waits as long as a starred one.
  return longerWaits ? "you know this well" : "you know this well, star it";
}

export function adjacentEntryId(entries: EntryRow[], currentId: number, direction: "previous" | "next"): number | null {
  const index = entries.findIndex((entry) => entry.id === currentId);
  if (index < 0) return null;
  const adjacent = direction === "previous" ? entries[index - 1] : entries[index + 1];
  return adjacent?.id ?? null;
}

export function detailNavigationLabel(entry: EntryRow | null, direction: "previous" | "next"): string {
  if (!entry) return direction === "previous" ? "←" : "→";
  return direction === "previous" ? `← ${entry.vocabulary}` : `${entry.vocabulary} →`;
}
