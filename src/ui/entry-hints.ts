import type { WorkbookRow } from "../data/db.js";
import type { TtsProvider } from "../tts/tts.js";
import { HINT_SEPARATOR, type KeyHint } from "./components/hint-bar.js";

/** Hints for the mark keys. A mark that cannot change right now is null. */
export function markHints({ starred, reviewSoon }: { starred: boolean | null; reviewSoon: boolean | null }): KeyHint[] {
  return [
    ...(starred === null ? [] : [`Ctrl+T ${starred ? "unstar" : "star"}`]),
    ...(reviewSoon === null ? [] : [reviewSoon ? "Ctrl+R unmark" : ["Ctrl+R review soon", "Ctrl+R soon"] as const]),
  ];
}

/** Hints for the keys that play a word and its examples, when its language has a voice. */
export function playHints(workbook: WorkbookRow, tts: Pick<TtsProvider, "supports">): KeyHint[] {
  const languageCode = workbook.vocabularyLanguageCode;
  if (!languageCode || !tts.supports(languageCode)) return [];
  return [[["P vocabulary", "1-5 examples", "S stop"].join(HINT_SEPARATOR), ["P/1-5 play", "S stop"].join(HINT_SEPARATOR)]];
}
