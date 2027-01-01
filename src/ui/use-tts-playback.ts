import { useEffect, useRef, useState } from "react";
import type { EntryRow, WorkbookRow } from "../data/db.js";
import { type TtsProvider } from "../tts/tts.js";
import { ttsTargetForKey, type TtsTarget } from "../tts/tts-target.js";

export type TtsPlayback = ReturnType<typeof useTtsPlayback>;

export function useTtsPlayback(tts: TtsProvider) {
  const [message, setMessage] = useState("");
  const timer = useRef<ReturnType<typeof setTimeout>>();
  const playing = useRef(0);
  function silence() {
    playing.current++;
    clearTimeout(timer.current);
    tts.stop();
  }
  function stop() {
    silence();
    setMessage("");
  }
  useEffect(() => silence, [tts]);
  function play(languageCode: string, { text, words }: TtsTarget, onEnd?: (played: boolean) => void) {
    const id = ++playing.current;
    const end = (played: boolean): void => { if (id === playing.current) onEnd?.(played); };
    clearTimeout(timer.current);
    setMessage("");
    void tts.speak({
      languageCode, text, words,
      onStatus(status) {
        setMessage(status);
        timer.current = setTimeout(() => setMessage(""), 2_500);
      },
    }).then(() => end(true), (error: unknown) => {
      clearTimeout(timer.current);
      setMessage(error instanceof Error ? error.message : "Could not play audio.");
      end(false);
    });
  }
  /**
   * Handles the keys that `playHints` lists. Returns false for any other key. `onEnd` is called when the sound was heard to its end, or
   * could not be played, but not when something stopped it.
   */
  function pressKey(workbook: WorkbookRow, entry: EntryRow, input: string, onEnd?: (played: boolean) => void): boolean {
    if (input.toLowerCase() === "s") { stop(); return true; }
    const languageCode = workbook.vocabularyLanguageCode;
    const target = languageCode && tts.supports(languageCode) ? ttsTargetForKey(workbook, entry, input) : null;
    if (languageCode && target) play(languageCode, target, onEnd);
    return target !== null;
  }
  return { message, stop, pressKey };
}
