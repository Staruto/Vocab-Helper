import { EntryRow } from "../data/db.js";
import { calendarDay, shortDay } from "../domain/calendar.js";
import type { KeyHint } from "./components/hint-bar.js";
import { markHints } from "./entry-hints.js";
import { backend } from "./services.js";

type MarkChange = { entry: EntryRow; message: string; /** The same result, naming the word. */ listMessage: string; failed: boolean };

/** Adds or removes the star or the △ mark. When the change is refused, the entry stays as it was and the message says why. */
function changeMark(entry: EntryRow, save: () => EntryRow, describe: (saved: EntryRow, nextTest: string) => string, describeWord: (saved: EntryRow, nextTest: string) => string): MarkChange {
  try {
    const saved = save();
    const nextTest = calendarDay(saved.nextTestDeadline ?? "");
    return { entry: saved, message: describe(saved, `Next test: ${nextTest}`), listMessage: `${saved.vocabulary} ${describeWord(saved, `Next test ${shortDay(nextTest)}`)}`, failed: false };
  } catch (caught) {
    const message = caught instanceof Error ? caught.message : "Could not change the word.";
    return { entry, message, listMessage: message, failed: true };
  }
}

export function toggleStar(entry: EntryRow): MarkChange {
  return changeMark(entry, () => backend.setStarred(entry.id, !entry.starred),
    (saved, nextTest) => saved.starred ? `Starred. ${nextTest}. A mistake removes the star.` : `Star removed. ${nextTest}.`,
    (saved, nextTest) => saved.starred ? `starred ★. ${nextTest}. A mistake removes the star.` : `unstarred. ${nextTest}.`);
}

export function toggleReviewSoon(entry: EntryRow): MarkChange {
  if (!entry.lastTested) return changeMark(entry, () => backend.setReviewSoon(entry.id, !entry.reviewSoon),
    (saved) => saved.reviewSoon ? "Marked to learn first, before other new words." : "Mark removed. New words come in the order you added them.",
    (saved) => saved.reviewSoon ? "marked △. Tests take it before other new words." : "unmarked.");
  return changeMark(entry, () => backend.setReviewSoon(entry.id, !entry.reviewSoon),
    (saved, nextTest) => saved.reviewSoon ? `Marked to review soon. ${nextTest}, before other reviews.` : `Mark removed. ${nextTest}.`,
    (saved, nextTest) => saved.reviewSoon ? `marked △. ${nextTest}, before other reviews.` : `unmarked. ${nextTest}.`);
}

/** Hints for the mark keys that work on this entry. */
export function entryMarkHints(entry: EntryRow): KeyHint[] {
  return markHints({
    starred: entry.tier === "green" ? entry.starred : null,
    reviewSoon: entry.starred ? null : entry.reviewSoon,
    isNew: !entry.lastTested,
  });
}
