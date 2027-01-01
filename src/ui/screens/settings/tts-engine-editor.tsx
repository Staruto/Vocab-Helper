import React, { useEffect, useRef, useState } from "react";
import { Box, Text, useInput } from "ink";
import { HintBar, type KeyHint } from "../../components/hint-bar.js";
import { TitleText } from "../../components/page-title.js";
import { ChoiceRow } from "../../components/choice-row.js";
import { CaretInputLine } from "../../components/text-input.js";
import { createTtsVoicePreview } from "../../../tts/tts-catalog.js";
import {
  AZURE_KEY_ENV, effectiveAzure, effectivePhonon, effectiveVoicevox, isVoicevoxEngine, MAX_VOICEVOX_SPEED, MIN_VOICEVOX_SPEED,
  normalizeAzureRegion, normalizePhononProgram, normalizeVoicevoxEndpoint, voicevoxEngines, voicevoxVoiceLabel, type ConfigurableEngine,
  type TtsEngineConfigStore, type VoicevoxPreferences,
} from "../../../tts/tts-engine-config.js";
import { checkedAge, ttsStatusDisplay, type TtsStatus } from "../../../tts/tts-status.js";
import { listPhononVoices, type PhononVoice } from "../../../tts/providers/phonon-en-tts.js";
import { listVoicevoxCharacters, type VoicevoxCharacter } from "../../../tts/providers/voicevox-ja-tts.js";
import { displayWidth, truncate } from "../../text-layout.js";
import { AUXILIARY_TEXT_COLOR, ERROR_COLOR, SUCCESS_COLOR, TTS_STATUS_COLORS } from "../../theme.js";

export type TtsEngineEditing = {
  store: TtsEngineConfigStore;
  onSaved: (engine: ConfigurableEngine) => void;
  createPreview?: typeof createTtsVoicePreview;
};

type Props = {
  engine: ConfigurableEngine;
  width: number;
  height: number;
  editing: TtsEngineEditing;
  status?: TtsStatus;
  inUse: boolean;
  playbackNotice?: string;
  onClose: (saved?: boolean) => void;
  onQuit: () => void;
};

type Picker =
  | { kind: "loading" }
  | { kind: "error"; message: string }
  | { kind: "character"; index: number; endpoint: string; characters: VoicevoxCharacter[] }
  | { kind: "style"; index: number; endpoint: string; characters: VoicevoxCharacter[]; characterIndex: number }
  | { kind: "phonon"; index: number; voices: PhononVoice[] };

type TextRow = "endpoint" | "region" | "azure-voice" | "program";
type EditorRow = TextRow | "voicevox-voice" | "speed" | "phonon-voice" | "test";
const voicevoxRows: EditorRow[] = ["endpoint", "voicevox-voice", "speed", "test"];
const azureRows: EditorRow[] = ["region", "azure-voice", "test"];
const phononRows: EditorRow[] = ["program", "phonon-voice", "test"];
const rowLabels: Record<EditorRow, string> = {
  endpoint: "Endpoint", region: "Region", program: "Program", speed: "Speed", test: "Test voice",
  "voicevox-voice": "Voice", "azure-voice": "Voice", "phonon-voice": "Voice",
};
const MIN_FULL_HEIGHT = 20;

function isTextRow(row: EditorRow): row is TextRow {
  return row === "endpoint" || row === "region" || row === "azure-voice" || row === "program";
}

export function TtsEngineEditor({ engine, width, height, editing, status, inUse, playbackNotice, onClose, onQuit }: Props): JSX.Element {
  const { store, createPreview = createTtsVoicePreview } = editing;
  const [saved] = useState(store.preferences);
  const [draft, setDraft] = useState(saved);
  const [index, setIndex] = useState(0);
  const [picker, setPicker] = useState<Picker>();
  const [buffer, setBuffer] = useState<string>();
  const [confirmDiscard, setConfirmDiscard] = useState(false);
  const [replaceUnreadable, setReplaceUnreadable] = useState(false);
  const [message, setMessage] = useState(store.hasLoadError(engine) ? "Could not read saved settings. Edit or reset a field to replace them." : "");
  const saving = useRef(false);
  const speakersRequest = useRef<AbortController>();
  const preview = useRef<ReturnType<typeof createTtsVoicePreview>>();

  // VOICEVOX and AivisSpeech have the same fields, each with its own values.
  const voicevoxEngine = isVoicevoxEngine(engine) ? engine : "voicevox";
  const rows = engine === "azure" ? azureRows : engine === "phonon" ? phononRows : voicevoxRows;
  const focused = rows[index];
  const voicevox = effectiveVoicevox(draft[voicevoxEngine], voicevoxEngine);
  const savedVoicevox = effectiveVoicevox(saved[voicevoxEngine], voicevoxEngine);
  const azure = effectiveAzure(draft.azure);
  const phonon = effectivePhonon(draft.phonon);
  const title = `${engine === "azure" ? "Azure Speech" : engine === "phonon" ? "Phonon" : voicevoxEngines[engine].name} settings`;
  const hasAzureKey = Boolean(process.env[AZURE_KEY_ENV]?.trim());
  const testBlock = engine === "azure" && !hasAzureKey ? "set the key to test" : playbackNotice ? "requires Windows" : undefined;
  const changed: Record<EditorRow, boolean> = {
    endpoint: draft[voicevoxEngine].endpoint !== saved[voicevoxEngine].endpoint,
    "voicevox-voice": JSON.stringify(draft[voicevoxEngine].voice) !== JSON.stringify(saved[voicevoxEngine].voice)
      || Boolean(voicevox.voice) !== Boolean(savedVoicevox.voice),
    speed: draft[voicevoxEngine].speed !== saved[voicevoxEngine].speed,
    region: draft.azure.region !== saved.azure.region,
    "azure-voice": draft.azure.voice !== saved.azure.voice,
    program: draft.phonon.program !== saved.phonon.program,
    "phonon-voice": draft.phonon.voice !== saved.phonon.voice,
    test: false,
  };
  const dirty = replaceUnreadable || rows.some((row) => changed[row]);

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

  function changeVoicevox(values: VoicevoxPreferences): void {
    changeDraft((current) => ({ ...current, [voicevoxEngine]: { ...current[voicevoxEngine], ...values } }));
  }

  async function loadVoices(): Promise<void> {
    stopPreview();
    setMessage("");
    speakersRequest.current?.abort();
    const request = new AbortController();
    speakersRequest.current = request;
    setPicker({ kind: "loading" });
    try {
      if (engine === "phonon") {
        const voices = await listPhononVoices(phonon.program, request.signal);
        if (!request.signal.aborted) setPicker({ kind: "phonon", index: Math.max(0, voices.findIndex(({ name }) => name === phonon.voice)), voices });
        return;
      }
      const endpoint = normalizeVoicevoxEndpoint(draft[voicevoxEngine].endpoint ?? voicevox.endpoint);
      const characters = await listVoicevoxCharacters(endpoint, request.signal, undefined, voicevoxEngine);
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
    if (testBlock) return;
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
    } catch (error) {
      setMessage(error instanceof Error ? error.message : "Could not save engine settings.");
      saving.current = false;
      return;
    }
    editing.onSaved(engine);
    onClose(true);
  }

  function resetField(): void {
    if (focused === "test") return;
    setBuffer(undefined);
    if (store.hasLoadError(engine)) setReplaceUnreadable(true);
    if (focused === "endpoint") changeVoicevox({ endpoint: undefined });
    if (focused === "voicevox-voice") changeVoicevox({ voice: undefined });
    if (focused === "speed") changeVoicevox({ speed: undefined });
    if (focused === "region") changeDraft((current) => ({ ...current, azure: { ...current.azure, region: undefined } }));
    if (focused === "azure-voice") changeDraft((current) => ({ ...current, azure: { ...current.azure, voice: undefined } }));
    if (focused === "program") changeDraft((current) => ({ ...current, phonon: { ...current.phonon, program: undefined } }));
    if (focused === "phonon-voice") changeDraft((current) => ({ ...current, phonon: { ...current.phonon, voice: undefined } }));
  }

  function textValue(row: TextRow): string {
    if (row === "endpoint") return draft[voicevoxEngine].endpoint ?? voicevox.endpoint;
    if (row === "region") return draft.azure.region ?? azure.region;
    if (row === "program") return phonon.program;
    return draft.azure.voice ?? azure.voice;
  }

  function stageText(row: TextRow, value: string): void {
    setBuffer(undefined);
    if (value === textValue(row)) return;
    let text = value.trim();
    try {
      if (row === "endpoint") text = normalizeVoicevoxEndpoint(text);
      if (row === "region" && text) text = normalizeAzureRegion(text);
      if (row === "program" && text) text = normalizePhononProgram(text);
    } catch { /* Keep invalid input in the draft for correction on save. */ }
    if (row === "endpoint") {
      changeVoicevox({ endpoint: text === savedVoicevox.endpoint ? saved[voicevoxEngine].endpoint : text });
    } else if (row === "region") {
      changeDraft((current) => ({ ...current, azure: { ...current.azure, region: text || undefined } }));
    } else if (row === "program") {
      // An empty program goes back to the command that Phonon installs.
      const program = text === effectivePhonon(saved.phonon).program ? saved.phonon.program : text || undefined;
      changeDraft((current) => ({ ...current, phonon: { ...current.phonon, program } }));
    } else {
      const voice = text === effectiveAzure(saved.azure).voice ? saved.azure.voice : text;
      changeDraft((current) => ({ ...current, azure: { ...current.azure, voice } }));
    }
  }

  useInput((input, key) => {
    if (saving.current) return;
    if (key.ctrl && input === "c") { speakersRequest.current?.abort(); stopPreview(); onQuit(); return; }
    if (confirmDiscard) {
      if (key.return) onClose();
      else if (key.escape) setConfirmDiscard(false);
      return;
    }
    if (picker) {
      if (key.escape) {
        speakersRequest.current?.abort();
        setPicker(picker.kind === "style" ? { ...picker, kind: "character", index: picker.characterIndex } : undefined);
      } else if (picker.kind === "error" && key.return) void loadVoices();
      else if (picker.kind === "phonon") {
        if (key.upArrow || key.downArrow) {
          setPicker({ ...picker, index: Math.min(picker.voices.length - 1, Math.max(0, picker.index + (key.upArrow ? -1 : 1))) });
        } else if (key.return) {
          const { name } = picker.voices[picker.index];
          const voice = name === effectivePhonon(saved.phonon).voice ? saved.phonon.voice : name;
          changeDraft((current) => ({ ...current, phonon: { ...current.phonon, voice } }));
          setPicker(undefined);
        }
      } else if (picker.kind === "character" || picker.kind === "style") {
        const character = picker.characters[picker.kind === "character" ? picker.index : picker.characterIndex];
        const length = picker.kind === "character" ? picker.characters.length : character.styles.length;
        if (key.upArrow || key.downArrow) {
          setPicker({ ...picker, index: Math.min(length - 1, Math.max(0, picker.index + (key.upArrow ? -1 : 1))) });
        } else if (key.return && picker.kind === "character") {
          const styleIndex = character.styles.findIndex(({ id }) => id === voicevox.speaker);
          setPicker({ ...picker, kind: "style", characterIndex: picker.index, index: Math.max(0, styleIndex) });
        } else if (key.return && picker.kind === "style") {
          const style = character.styles[picker.index];
          changeVoicevox({ voice: {
            endpoint: picker.endpoint, styleId: style.id, character: character.name, style: style.name, speakerUuid: character.speakerUuid,
          } });
          setPicker(undefined);
        }
      }
      return;
    }
    if (buffer !== undefined && isTextRow(focused)) {
      if (key.return) stageText(focused, buffer);
      else if (key.escape) setBuffer(undefined);
      else if (key.ctrl && input === "r") resetField();
      else if (key.ctrl && input === "u") setBuffer("");
      return;
    }
    if (key.escape) {
      stopPreview();
      if (dirty) void save();
      else onClose();
    }
    else if (key.ctrl && input === "d" && dirty) { stopPreview(); setConfirmDiscard(true); }
    else if (key.upArrow || key.downArrow) setIndex((current) => Math.min(rows.length - 1, Math.max(0, current + (key.upArrow ? -1 : 1))));
    else if (key.ctrl && input === "r") resetField();
    else if (focused === "speed" && (key.leftArrow || key.rightArrow)) {
      const speed = Math.min(MAX_VOICEVOX_SPEED, Math.max(MIN_VOICEVOX_SPEED, (Math.round(voicevox.speed * 10) + (key.leftArrow ? -1 : 1)) / 10));
      if (speed !== voicevox.speed) {
        changeVoicevox({ speed: speed === savedVoicevox.speed ? saved[voicevoxEngine].speed : speed });
      }
    } else if (key.return) {
      if (isTextRow(focused)) { stopPreview(); setMessage(""); setBuffer(textValue(focused)); }
      else if (focused === "voicevox-voice" || focused === "phonon-voice") void loadVoices();
      else if (focused === "test") void testVoice();
    }
  });

  function renderRow(row: EditorRow): JSX.Element {
    const active = focused === row;
    const name = `${(rowLabels[row] + (changed[row] ? " *" : "")).padEnd(12)} `;
    if (active && buffer !== undefined) {
      return <CaretInputLine key={row} prefix={`> ${name}`} width={width} value={buffer} selectedRow onChange={setBuffer} />;
    }
    const value = isTextRow(row) ? textValue(row)
      : row === "voicevox-voice" ? voicevoxVoiceLabel(draft[voicevoxEngine], voicevoxEngine)
      : row === "phonon-voice" ? phonon.voice
      : row === "speed" ? `‹ ${voicevox.speed.toFixed(1)}× ›`
      : testBlock ? `▷ ${testBlock}` : "▶ play sample";
    return <ChoiceRow key={row} text={name + value} selected={active} width={width} color={row === "test" && testBlock ? AUXILIARY_TEXT_COLOR : undefined} />;
  }

  if (picker) {
    const pageSize = Math.max(1, height - 3);
    return <Box width={width} flexDirection="column">
      {picker.kind === "loading" || picker.kind === "error" ? <TitleText>{engine === "phonon" ? "VOICE" : "VOICE · choose character"}</TitleText> : null}
      {picker.kind === "loading" ? <Text>Loading voices…</Text> : null}
      {picker.kind === "error" ? <Text color={ERROR_COLOR} wrap="truncate-end">{picker.message}</Text> : null}
      {picker.kind === "character" || picker.kind === "style" || picker.kind === "phonon" ? <VoiceChoices picker={picker} pageSize={pageSize} width={width} /> : null}
      <HintBar hints={[...(picker.kind === "loading" ? [] : picker.kind === "error" ? ["Enter retry"] : [["↑↓ choose", "↑↓"] as const, "Enter select"]), "Esc back"]} width={width} />
    </Box>;
  }
  if (confirmDiscard) return <Box width={width} flexDirection="column">
    <TitleText>{title}</TitleText>
    <Text>Discard engine changes?</Text>
    <HintBar hints={["Enter discard", ["Esc continue editing", "Esc continue"]]} width={width} />
  </Box>;

  const compactRows = height < MIN_FULL_HEIGHT;
  const blank = compactRows ? null : <Text>{" "}</Text>;
  const badge = inUse ? "✓ in use" : "○ not in use";
  const compactHeading = width < 48;
  const heading = truncate(`${title}${dirty ? " · modified" : ""}`, Math.max(1, compactHeading ? width : width - displayWidth(badge) - 1));
  const badgeText = <Text color={inUse ? SUCCESS_COLOR : AUXILIARY_TEXT_COLOR}>{badge}</Text>;
  const statusStyle = status && ttsStatusDisplay[status.state];
  const age = status?.checkedAt === undefined ? "" : ` · ${checkedAge(status.checkedAt)}`;
  const statusLine = statusStyle
    ? `${statusStyle.icon} ${statusStyle.label}${status.detail && status.state !== "configured" ? ` · ${status.detail}` : ""}`
    : "—";
  const editHint = focused === "speed" ? "←→ adjust" : focused === "voicevox-voice" || focused === "phonon-voice" ? "Enter voices"
    : focused === "test" ? testBlock ? undefined : "Enter play" : "Enter edit";
  const hints: KeyHint[] = buffer !== undefined ? ["Enter keep", ["Ctrl+U clear", "Ctrl+U"], "Esc cancel"] : [
    ["↑↓ choose", "↑↓"], ...(editHint ? [editHint] : []), ...(focused === "test" ? [] : [["Ctrl+R reset", "Ctrl+R"] as const]),
    ...(dirty ? ["Ctrl+D discard", ["Esc save & back", "Esc save"] as const] : ["Esc back"]),
  ];
  return <Box width={width} flexDirection="column">
    <TitleText>{heading}
      {compactHeading ? null : <>{" ".repeat(Math.max(1, width - displayWidth(heading) - displayWidth(badge)))}{badgeText}</>}
    </TitleText>
    {compactHeading ? badgeText : null}
    {dirty ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">
      Settings changed. They will be checked when you leave.
    </Text> : null}
    {blank}
    {compactRows ? null : <Text bold>Status</Text>}
    <Text color={status ? TTS_STATUS_COLORS[status.state] : AUXILIARY_TEXT_COLOR} wrap="truncate-end">
      {"  "}{truncate(statusLine, Math.max(1, width - 2 - displayWidth(age)))}{age}
    </Text>
    {status?.state === "configured" ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">
      {"  "}{testBlock ? "Press R on the table to check." : "Press R on the table, or play a sample."}
    </Text> : null}
    {blank}
    {engine === "azure" ? <>
      {compactRows ? null : <Text bold>Credentials</Text>}
      <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">
        {"  Key          "}{hasAzureKey ? "● set in environment" : width < 64 ? "○ not set" : `○ ${AZURE_KEY_ENV} not set`}
      </Text>
      {!hasAzureKey && width < 64 ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{"  "}{AZURE_KEY_ENV}</Text> : null}
      {renderRow("region")}
    </> : <>
      {compactRows ? null : <Text bold>{engine === "phonon" ? "Engine" : "Connection"}</Text>}
      {renderRow(engine === "phonon" ? "program" : "endpoint")}
    </>}
    {blank}
    {compactRows ? null : <Text bold>Voice</Text>}
    {engine === "azure" ? renderRow("azure-voice") : engine === "phonon" ? renderRow("phonon-voice") : <>{renderRow("voicevox-voice")}{renderRow("speed")}</>}
    {renderRow("test")}
    <Text wrap="truncate-end">{message || " "}</Text>
    <HintBar hints={hints} width={width} />
  </Box>;
}

function VoiceChoices({ picker, pageSize, width }: { picker: Extract<Picker, { kind: "character" | "style" | "phonon" }>; pageSize: number; width: number }): JSX.Element {
  const title = picker.kind === "phonon" ? "VOICE" : picker.kind === "character" ? "VOICE · choose character" : "VOICE · choose style";
  const choices = picker.kind === "phonon" ? picker.voices.map(({ name, description }) => ({ name: `${name.padEnd(12)} ${description}`.trimEnd() }))
    : picker.kind === "character" ? picker.characters : picker.characters[picker.characterIndex].styles;
  const start = Math.max(0, Math.min(picker.index - Math.floor(pageSize / 2), choices.length - pageSize));
  return <>
    <TitleText>{title}{"  "}({picker.index + 1}/{choices.length})</TitleText>
    {choices.slice(start, start + pageSize).map(({ name }, offset) => {
      const index = start + offset;
      return <ChoiceRow key={index} text={name} selected={index === picker.index} width={width} />;
    })}
  </>;
}
