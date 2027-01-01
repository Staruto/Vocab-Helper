import { useEffect, useRef, useState } from "react";
import type { EntryRow, WorkbookRow } from "../data/db.js";
import { type TtsProvider } from "../tts/tts.js";
import { ttsTargetForKey, type TtsTarget } from "../tts/tts-target.js";

export type TtsPlayback = ReturnType<typeof useTtsPlayback>;

export function useTtsPlayback(tts: TtsProvider) {
  const [message, setMessage] = useState("");
  const timer = useRef<ReturnType<typeof setTimeout>>();
  function stop() {
    clearTimeout(timer.current);
    tts.stop();
    setMessage("");
  }
  useEffect(() => () => { clearTimeout(timer.current); tts.stop(); }, [tts]);
  function play(languageCode: string, { text, words }: TtsTarget) {
    clearTimeout(timer.current);
    setMessage("");
    void tts.speak({
      languageCode, text, words,
      onStatus(status) {
        setMessage(status);
        timer.current = setTimeout(() => setMessage(""), 2_500);
      },
    }).catch((error: unknown) => {
      clearTimeout(timer.current);
      setMessage(error instanceof Error ? error.message : "Could not play audio.");
    });
  }
  /** Handles the keys that `playHints` lists. Returns false for any other key. */
  function pressKey(workbook: WorkbookRow, entry: EntryRow, input: string): boolean {
    if (input.toLowerCase() === "s") { stop(); return true; }
    const languageCode = workbook.vocabularyLanguageCode;
    const target = languageCode && tts.supports(languageCode) ? ttsTargetForKey(workbook, entry, input) : null;
    if (languageCode && target) play(languageCode, target);
    return target !== null;
  }
  return { message, stop, pressKey };
}
