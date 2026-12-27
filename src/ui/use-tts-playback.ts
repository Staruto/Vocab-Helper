import { useEffect, useRef, useState } from "react";
import { type TtsProvider } from "../tts/tts.js";

export function useTtsPlayback(tts: TtsProvider) {
  const [message, setMessage] = useState("");
  const timer = useRef<ReturnType<typeof setTimeout>>();
  function stop() {
    clearTimeout(timer.current);
    tts.stop();
    setMessage("");
  }
  useEffect(() => () => { clearTimeout(timer.current); tts.stop(); }, [tts]);
  function play(languageCode: string, text: string) {
    clearTimeout(timer.current);
    setMessage("");
    void tts.speak({
      languageCode, text,
      onStatus(status) {
        setMessage(status);
        timer.current = setTimeout(() => setMessage(""), 2_500);
      },
    }).catch((error: unknown) => {
      clearTimeout(timer.current);
      setMessage(error instanceof Error ? error.message : "Could not play audio.");
    });
  }
  return { message, stop, play };
}
