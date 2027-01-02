import { useEffect, useState } from "react";
import { useInput } from "ink";
import { listPhononVoices } from "../../../tts/providers/phonon-en-tts.js";
import { listVoicevoxCharacters } from "../../../tts/providers/voicevox-ja-tts.js";
import { effectivePhonon, effectiveVoicevox, voicevoxEngines, type EnginePreferences, type VoicevoxEngine } from "../../../tts/tts-engine-config.js";
import type { KeyHint } from "../../components/hint-bar.js";
import { rowMarker, SettingList, SettingRow, type SettingLine } from "../../components/setting-rows.js";
import { displayWidth, padLine } from "../../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../../theme.js";
import { errorText, type PanelMessage, type SettingsPanel } from "./settings-panel.js";

type VoiceSettings = Pick<EnginePreferences[VoicevoxEngine | "phonon"], "voice">;
type Voice = { name: string; note: string; current: boolean; settings: VoiceSettings };
/** A character of VOICEVOX or AivisSpeech has its styles as voices. */
type Character = Omit<Voice, "settings"> & { styles: Voice[] };

async function loadVoices(engine: VoicevoxEngine | "phonon", preferences: EnginePreferences, signal: AbortSignal): Promise<(Voice | Character)[]> {
  if (engine === "phonon") {
    const { program, voice } = effectivePhonon(preferences.phonon);
    return (await listPhononVoices(program, signal)).map(({ name, description }) => ({ name, note: description, current: name === voice, settings: { voice: name } }));
  }
  const { endpoint, voice } = effectiveVoicevox(preferences[engine], engine);
  return (await listVoicevoxCharacters(endpoint, signal, undefined, engine)).map(({ name, speakerUuid, styles }): Character => {
    const voices = styles.map((style): Voice => ({
      name: style.name, note: "", current: style.id === voice?.styleId && (!voice.speakerUuid || voice.speakerUuid === speakerUuid),
      settings: { voice: { endpoint, styleId: style.id, character: name, style: style.name, speakerUuid } },
    }));
    return { name, note: voices.map((style) => style.name).join(", "), current: voices.some(({ current }) => current), styles: voices };
  });
}

const currentIndex = (voices: readonly { current: boolean }[]): number => Math.max(0, voices.findIndex(({ current }) => current));

type Props = {
  panel: SettingsPanel;
  engine: VoicevoxEngine | "phonon";
  preferences: EnginePreferences;
  /** With the chosen voice, or without one after Esc. */
  onClose: (settings?: VoiceSettings) => void;
};

/** The voices that an engine has now, in place of the rows of the TTS section. */
export function TtsVoicePicker({ panel, engine, preferences, onClose }: Props): JSX.Element {
  const { width } = panel;
  const [attempt, setAttempt] = useState(0);
  const [voices, setVoices] = useState<(Voice | Character)[]>([]);
  const [index, setIndex] = useState(0);
  /** The position in the list of the character whose styles are shown. */
  const [characterIndex, setCharacterIndex] = useState<number>();
  const [message, setMessage] = useState<PanelMessage>();
  useEffect(() => {
    const request = new AbortController();
    setMessage({ text: "Loading voices…" });
    loadVoices(engine, preferences, request.signal).then((loaded) => {
      if (request.signal.aborted) return;
      setVoices(loaded); setIndex(currentIndex(loaded)); setMessage(undefined);
    }, (error: unknown) => { if (!request.signal.aborted) setMessage({ text: errorText(error, "Could not load voices."), error: true }); });
    return () => request.abort();
  }, [attempt]);

  const character = characterIndex === undefined ? undefined : voices[characterIndex] as Character;
  const shown: (Voice | Character)[] = character?.styles ?? voices;
  const selected = shown[index];

  useInput((input, key) => {
    if (!panel.focused) return;
    if (key.escape) {
      if (characterIndex === undefined) { onClose(); return; }
      setIndex(characterIndex); setCharacterIndex(undefined); setMessage(undefined);
    } else if (key.ctrl && input === "s") {
      if (selected) setMessage({ text: "Press Enter to choose a voice, then press Ctrl+S." });
    } else if (!selected) {
      if (key.return && message?.error) setAttempt(attempt + 1);
    } else if (key.upArrow || key.downArrow) {
      setMessage(undefined); setIndex(Math.min(shown.length - 1, Math.max(0, index + (key.upArrow ? -1 : 1))));
    } else if (key.return) {
      if ("settings" in selected) { onClose(selected.settings); return; }
      setCharacterIndex(index); setIndex(currentIndex(selected.styles)); setMessage(undefined);
    }
  });

  const name = engine === "phonon" ? "Phonon" : voicevoxEngines[engine].name;
  const nameWidth = Math.min(Math.max(1, width - 4), Math.max(0, ...shown.map((voice) => displayWidth(voice.name))) + 3);
  const lines = shown.map((voice, voiceIndex): SettingLine => {
    const focused = voiceIndex === index;
    return { id: String(voiceIndex), focused, element: <SettingRow focused={focused} width={width} cells={[
      { text: rowMarker(focused) + padLine(voice.name, nameWidth) }, { text: [voice.current ? "current" : "", voice.note].filter(Boolean).join(" · "), color: AUXILIARY_TEXT_COLOR },
    ]} /> };
  });
  const hints: KeyHint[] = selected ? [["↑↓ choose", "↑↓"], "styles" in selected ? "Enter styles" : "Enter use"] : message?.error ? ["Enter try again"] : [];
  const detail = !selected ? "" : "styles" in selected ? "Choose a character, then one of its styles." : "You can play it with Test voice before you save.";
  return <SettingList header={`  ${character ? `${name} › ${character.name}` : `${name} voices`}${selected ? `  ${index + 1} of ${shown.length}` : ""}`} lines={lines}
    detail={message?.text ?? detail} danger={message?.error} hints={[...hints, "Esc back"]} width={width} height={panel.height} maxRows={panel.maxRows} />;
}
