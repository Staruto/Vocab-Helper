import { EntryRow } from "../data/db.js";
import { calendarDay } from "../domain/calendar.js";
import { type KeyHint } from "./components/setting-rows.js";
import { backend } from "./services.js";

type MarkChange = { entry: EntryRow; message: string };

/** Adds or removes the star or the review-soon mark. When the change is refused, the entry stays as it was and the message says why. */
function changeMark(entry: EntryRow, save: () => EntryRow, describe: (saved: EntryRow, nextTest: string) => string): MarkChange {
  try {
    const saved = save();
    return { entry: saved, message: describe(saved, `Next test: ${calendarDay(saved.nextTestDeadline ?? "")}`) };
  } catch (caught) {
    return { entry, message: caught instanceof Error ? caught.message : "Could not change the word." };
  }
}

export function toggleStar(entry: EntryRow): MarkChange {
  return changeMark(entry, () => backend.setStarred(entry.id, !entry.starred),
    (saved, nextTest) => saved.starred ? `Starred. ${nextTest}. A mistake removes the star.` : `Star removed. ${nextTest}.`);
}

export function toggleReviewSoon(entry: EntryRow): MarkChange {
  return changeMark(entry, () => backend.setReviewSoon(entry.id, !entry.reviewSoon),
    (saved, nextTest) => saved.reviewSoon ? `Marked to review soon. ${nextTest}, before other words.` : `Mark removed. ${nextTest}.`);
}

/** Hints for the mark keys that work on this entry. */
export function markHints(entry: EntryRow): KeyHint[] {
  return [
    ...(entry.tier === "green" ? [`Ctrl+T ${entry.starred ? "unstar" : "star"}`] : []),
    ...(entry.lastTested && !entry.starred ? [entry.reviewSoon ? "Ctrl+R unmark" : ["Ctrl+R review soon", "Ctrl+R soon"] as const] : []),
  ];
}
