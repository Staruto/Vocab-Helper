import React, { useEffect, useRef, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { CaretInputLine } from "./text-input.js";
import { createTtsVoicePreview } from "./tts-catalog.js";
import {
  AZURE_KEY_ENV, effectiveAzure, effectiveVoicevox, MAX_VOICEVOX_SPEED, MIN_VOICEVOX_SPEED,
  normalizeVoicevoxEndpoint, voicevoxVoiceLabel, type ConfigurableEngine, type TtsEngineConfigStore,
} from "./tts-engine-config.js";
import { listVoicevoxCharacters, type VoicevoxCharacter } from "./voicevox-ja-tts.js";

export type TtsEngineEditing = {
  store: TtsEngineConfigStore;
  onSaved: (engine: ConfigurableEngine) => void;
  createPreview?: typeof createTtsVoicePreview;
};

type Props = {
  engine: ConfigurableEngine;
  width: number;
  editing: TtsEngineEditing;
  onClose: (saved?: boolean) => void;
  onQuit: () => void;
};

type Picker =
  | { kind: "loading" }
  | { kind: "error"; message: string }
  | { kind: "character"; index: number; endpoint: string; characters: VoicevoxCharacter[] }
  | { kind: "style"; index: number; endpoint: string; characters: VoicevoxCharacter[]; characterIndex: number };

type EditorRow = "endpoint" | "voicevox-voice" | "speed" | "region" | "azure-voice" | "test" | "save";
const voicevoxRows: EditorRow[] = ["endpoint", "voicevox-voice", "speed", "test", "save"];
const azureRows: EditorRow[] = ["region", "azure-voice", "test", "save"];
const auxiliary = "#8a8a8a";

export function TtsEngineEditor({ engine, width, editing, onClose, onQuit }: Props): JSX.Element {
  const { stdout } = useStdout();
  const { store, createPreview = createTtsVoicePreview } = editing;
  const [draft, setDraft] = useState(store.preferences);
  const [index, setIndex] = useState(0);
  const [picker, setPicker] = useState<Picker>();
  const [message, setMessage] = useState(store.hasLoadError(engine) ? "Could not read saved settings. Save to replace them." : "");
  const saving = useRef(false);
  const speakersRequest = useRef<AbortController>();
  const preview = useRef<ReturnType<typeof createTtsVoicePreview>>();

  const rows = engine === "voicevox" ? voicevoxRows : azureRows;
  const focused = rows[index];
  const voicevox = effectiveVoicevox(draft.voicevox);
  const azure = effectiveAzure(draft.azure);
  const title = engine === "voicevox" ? "Configure VOICEVOX" : "Configure Azure Speech";
  const hasAzureKey = Boolean(process.env[AZURE_KEY_ENV]?.trim());

  useEffect(() => () => {
    speakersRequest.current?.abort();
    preview.current?.stop();
    preview.current = undefined;
  }, []);

  function stopPreview(): void {
    preview.current?.stop();
    preview.current = undefined;
  }

  function changeDraft(change: (current: typeof draft) => typeof draft): void {
    stopPreview();
    setDraft(change);
    setMessage("");
  }

  async function loadSpeakers(): Promise<void> {
    stopPreview();
    setMessage("");
    speakersRequest.current?.abort();
    const request = new AbortController();
    speakersRequest.current = request;
    setPicker({ kind: "loading" });
    try {
      const endpoint = normalizeVoicevoxEndpoint(draft.voicevox.endpoint ?? voicevox.endpoint);
      const characters = await listVoicevoxCharacters(endpoint, request.signal);
      if (request.signal.aborted) return;
      const currentCharacter = characters.findIndex(({ speakerUuid, styles }) =>
        (!voicevox.voice?.speakerUuid || speakerUuid === voicevox.voice.speakerUuid) && styles.some(({ id }) => id === voicevox.speaker));
      setPicker({ kind: "character", index: Math.max(0, currentCharacter), endpoint, characters });
    } catch (error) {
      if (request.signal.aborted) return;
      setPicker({ kind: "error", message: error instanceof Error ? error.message : "Could not load voices." });
    }
  }

  async function testVoice(): Promise<void> {
    stopPreview();
    let playback: ReturnType<typeof createTtsVoicePreview> | undefined;
    try {
      playback = createPreview(engine, draft);
      preview.current = playback;
      setMessage("Playing sample…");
      await playback.play();
      if (preview.current === playback) setMessage("Test finished.");
    } catch (error) {
      if (!playback || preview.current === playback) setMessage(error instanceof Error ? error.message : "Could not play the sample.");
    } finally {
      if (playback && preview.current === playback) stopPreview();
    }
  }

  async function save(): Promise<void> {
    saving.current = true;
    stopPreview();
    setMessage("Saving engine settings…");
    try {
      await store.save(engine, draft[engine]);
      editing.onSaved(engine);
      onClose(true);
    } catch (error) {
      setMessage(error instanceof Error ? error.message : "Could not save engine settings.");
    } finally {
      saving.current = false;
    }
  }

  function resetField(): void {
    if (focused === "endpoint") changeDraft((current) => ({ ...current, voicevox: { ...current.voicevox, endpoint: undefined } }));
    if (focused === "voicevox-voice") changeDraft((current) => ({ ...current, voicevox: { ...current.voicevox, voice: undefined } }));
    if (focused === "speed") changeDraft((current) => ({ ...current, voicevox: { ...current.voicevox, speed: undefined } }));
    if (focused === "region") changeDraft((current) => ({ ...current, azure: { ...current.azure, region: undefined } }));
    if (focused === "azure-voice") changeDraft((current) => ({ ...current, azure: { ...current.azure, voice: undefined } }));
  }

  function changeText(row: "endpoint" | "region" | "azure-voice", text: string): void {
    if (row === "endpoint") changeDraft((current) => ({ ...current, voicevox: { ...current.voicevox, endpoint: text } }));
    else changeDraft((current) => ({ ...current, azure: { ...current.azure, [row === "region" ? "region" : "voice"]: text } }));
  }

  useInput((input, key) => {
    if (saving.current) return;
    if (key.ctrl && input === "c") { speakersRequest.current?.abort(); stopPreview(); onQuit(); return; }
    if (picker) {
      if (key.escape) {
        speakersRequest.current?.abort();
        setPicker(picker.kind === "style" ? { ...picker, kind: "character", index: picker.characterIndex } : undefined);
      } else if (picker.kind === "error" && key.return) void loadSpeakers();
      else if (picker.kind === "character" || picker.kind === "style") {
        const character = picker.characters[picker.kind === "character" ? picker.index : picker.characterIndex];
        const length = picker.kind === "character" ? picker.characters.length : character.styles.length;
        if (key.upArrow || key.downArrow) {
          setPicker({ ...picker, index: Math.min(length - 1, Math.max(0, picker.index + (key.upArrow ? -1 : 1))) });
        } else if (key.return && picker.kind === "character") {
          const styleIndex = character.styles.findIndex(({ id }) => id === voicevox.speaker);
          setPicker({ ...picker, kind: "style", characterIndex: picker.index, index: Math.max(0, styleIndex) });
        } else if (key.return && picker.kind === "style") {
          const style = character.styles[picker.index];
          changeDraft((current) => ({
            ...current,
            voicevox: { ...current.voicevox, voice: {
              endpoint: picker.endpoint, styleId: style.id, character: character.name, style: style.name, speakerUuid: character.speakerUuid,
            } },
          }));
          setPicker(undefined);
        }
      }
      return;
    }
    if (key.escape) { stopPreview(); onClose(); }
    else if (key.upArrow || key.downArrow) setIndex((current) => Math.min(rows.length - 1, Math.max(0, current + (key.upArrow ? -1 : 1))));
    else if (key.ctrl && input === "r") resetField();
    else if (key.ctrl && input === "u" && (focused === "endpoint" || focused === "region" || focused === "azure-voice")) changeText(focused, "");
    else if (focused === "speed" && (key.leftArrow || key.rightArrow)) {
      const speed = Math.min(MAX_VOICEVOX_SPEED, Math.max(MIN_VOICEVOX_SPEED, (Math.round(voicevox.speed * 10) + (key.leftArrow ? -1 : 1)) / 10));
      changeDraft((current) => ({ ...current, voicevox: { ...current.voicevox, speed } }));
    } else if (key.return) {
      if (focused === "voicevox-voice") void loadSpeakers();
      if (focused === "test") void testVoice();
      if (focused === "save") void save();
    }
  });

  function renderRow(row: EditorRow): JSX.Element {
    const active = focused === row;
    const marker = active ? "> " : "  ";
    if (row === "endpoint" || row === "region" || row === "azure-voice") {
      const label = row === "endpoint" ? "Endpoint" : row === "region" ? "Region" : "Voice";
      const value = row === "endpoint" ? voicevox.endpoint : row === "region" ? azure.region : azure.voice;
      const typedValue = row === "endpoint" ? draft.voicevox.endpoint : row === "region" ? draft.azure.region : draft.azure.voice;
      return <CaretInputLine key={row} prefix={`${marker}${label}: `} width={width} value={typedValue ?? value} focus={active && !saving.current}
        onChange={(text) => changeText(row, text)} />;
    }
    let label: string;
    switch (row) {
      case "voicevox-voice": label = `Voice   ‹ ${voicevoxVoiceLabel(draft.voicevox)} ›`; break;
      case "speed": label = `Speed   ‹ ${voicevox.speed.toFixed(1)}× ›`; break;
      case "test": label = "▶ Test voice"; break;
      case "save": label = "Save engine settings"; break;
    }
    return <Text key={row} inverse={active} wrap="truncate-end">{marker}{label}</Text>;
  }

  if (picker) {
    const pageSize = Math.max(1, (stdout?.rows ?? 24) - 6);
    return <Box width={width} flexDirection="column">
      <Text color="cyan" bold>{title}</Text>
      {picker.kind === "loading" ? <Text>Loading voices…</Text> : null}
      {picker.kind === "error" ? <Text color="red">{picker.message}</Text> : null}
      {picker.kind === "character" || picker.kind === "style" ? <VoiceChoices picker={picker} pageSize={pageSize} /> : null}
      <Text color={auxiliary} wrap="truncate-end">{picker.kind === "loading" ? "Esc back" : picker.kind === "error" ? "Enter retry | Esc back" : "↑↓ move | Enter choose | Esc back"}</Text>
    </Box>;
  }
  return <Box width={width} flexDirection="column">
    <Text color="cyan" bold>{title}</Text>
    {rows.map(renderRow)}
    {engine === "azure" ? <>
      <Text color={auxiliary}>{hasAzureKey ? "Key configured" : "Key missing"}</Text>
      {!hasAzureKey ? <Text color={auxiliary}>{AZURE_KEY_ENV}</Text> : null}
    </> : null}
    {message ? <Text>{message}</Text> : null}
    <Text color={auxiliary} wrap="truncate-end">{focused === "voicevox-voice" ? "Enter voices | Ctrl+R reset | Esc back" : focused === "speed" ? "←/→ adjust | Ctrl+R reset | Esc back" : focused === "test" || focused === "save" ? "↑↓ move | Enter confirm | Esc back" : "↑↓ move | Ctrl+R reset | Esc back"}</Text>
  </Box>;
}

function VoiceChoices({ picker, pageSize }: { picker: Extract<Picker, { kind: "character" | "style" }>; pageSize: number }): JSX.Element {
  const title = picker.kind === "character" ? "Choose a character" : `Style for ${picker.characters[picker.characterIndex].name}`;
  const choices = picker.kind === "character" ? picker.characters : picker.characters[picker.characterIndex].styles;
  const start = Math.max(0, Math.min(picker.index - Math.floor(pageSize / 2), choices.length - pageSize));
  return <>
    <Text bold wrap="truncate-end">{title}</Text>
    {choices.slice(start, start + pageSize).map(({ name }, offset) => {
      const index = start + offset;
      return <Text key={index} inverse={index === picker.index} wrap="truncate-end">{index === picker.index ? "> " : "  "}{name}</Text>;
    })}
  </>;
}
