import type { EntryRow, WorkbookRow } from "../data/db.js";
import type { TtsProvider } from "../tts/tts.js";
import { ttsTargetForKey } from "../tts/tts-target.js";
import { HINT_SEPARATOR, type KeyHint } from "./components/hint-bar.js";

/** Hints for the mark keys. A mark that cannot change right now is null. */
export function markHints({ starred, reviewSoon, isNew = false }: { starred: boolean | null; reviewSoon: boolean | null; isNew?: boolean }): KeyHint[] {
  const mark: KeyHint = isNew ? ["Ctrl+R learn first", "Ctrl+R first"] : ["Ctrl+R review soon", "Ctrl+R soon"];
  return [
    ...(starred === null ? [] : [`Ctrl+T ${starred ? "unstar" : "star"}`]),
    ...(reviewSoon === null ? [] : [reviewSoon ? "Ctrl+R unmark" : mark]),
  ];
}

/** Hints for the keys that play a word and its examples, when its language has a voice. */
export function playHints(workbook: WorkbookRow, entry: EntryRow, tts: Pick<TtsProvider, "supports">): KeyHint[] {
  const languageCode = workbook.vocabularyLanguageCode;
  if (!languageCode || !tts.supports(languageCode)) return [];
  const numbers = ["1", "2", "3", "4", "5"].filter((number) => ttsTargetForKey(workbook, entry, number));
  const count = numbers.length;
  const keys = count > 1 && numbers[count - 1] === String(count) ? `1-${count}` : numbers.join(",");
  return [[
    ["P vocabulary", ...(count ? [`${keys} ${count > 1 ? "examples" : "example"}`] : []), "S stop"].join(HINT_SEPARATOR),
    [`${["P", ...(count ? [keys] : [])].join("/")} play`, "S stop"].join(HINT_SEPARATOR),
  ]];
}
