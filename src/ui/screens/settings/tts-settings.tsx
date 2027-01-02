import { useEffect, useRef, useState } from "react";
import { Box } from "ink";
import type { TtsSettings as SavedTtsSettings } from "../../../data/db.js";
import type { createTtsVoicePreview } from "../../../tts/tts-catalog.js";
import {
  AZURE_KEY_ENV, DEFAULT_AZURE_VOICE, DEFAULT_PHONON_PROGRAM, effectiveAzure, effectiveEngine, effectivePhonon, effectiveVoicevox, isVoicevoxEngine,
  MAX_VOICEVOX_SPEED, MIN_VOICEVOX_SPEED, validateEnginePreferences, voicevoxEngines, voicevoxVoiceLabel,
  type ConfigurableEngine, type EnginePreferences, type TtsEngineConfigStore, type VoicevoxEngine,
} from "../../../tts/tts-engine-config.js";
import { checkedAge, ttsStatusDisplay, type TtsEngineStatusStore, type TtsStatusState } from "../../../tts/tts-status.js";
import { AUXILIARY_TEXT_COLOR, TTS_STATUS_COLORS } from "../../theme.js";
import { differs, errorText, SettingRowsPanel, type PanelMessage, type SettingRowDefinition, type SettingsPanel } from "./settings-panel.js";
import { TtsVoicePicker } from "./tts-voice-picker.js";

export type SettingsTtsStatus = Pick<TtsEngineStatusStore, "subscribe" | "getRevision" | "getOptions" | "read" | "recheck" | "setupError" | "selectionNotice" | "playbackNotice">;
type TtsVoicePreview = ReturnType<typeof createTtsVoicePreview>;
export type SettingsTtsEngines = {
  store: Pick<TtsEngineConfigStore, "preferences" | "hasLoadError" | "save">;
  createPreview: (engine: ConfigurableEngine, preferences: EnginePreferences) => TtsVoicePreview;
};
export type TtsSettingsDraft = SavedTtsSettings & {
  /** The settings of each engine with unsaved changes. */
  engines: Partial<EnginePreferences>;
};

type EngineOption = ReturnType<SettingsTtsStatus["getOptions"]>[number];
type Props = {
  panel: SettingsPanel;
  draft: TtsSettingsDraft;
  saved: TtsSettingsDraft;
  ttsStatus: SettingsTtsStatus;
  engines: SettingsTtsEngines;
  onChange: (draft: TtsSettingsDraft) => void;
};

/** The states that need no explanation beside them. */
const PLAIN_STATES: readonly TtsStatusState[] = ["ready", "configured", "checking"];

function statusDetail({ editor, status: { state, hints, checkedAt } }: EngineOption): string {
  if (state === "checking") return "Checking the engine.";
  if (state === "configured") return "The engine has not been checked with these settings.";
  const age = checkedAt === undefined ? "" : `It was ${checkedAge(checkedAt)}.`;
  const advice = hints?.join(" ") ?? (state === "unreachable" && editor && isVoicevoxEngine(editor) ? `Is ${voicevoxEngines[editor].name} running? Is the endpoint correct?` : "");
  return [advice, age].filter(Boolean).join(" ") || (state === "not-configured" ? "Set it up in the rows below." : "");
}

/** The shell re-renders this section when an engine's status changes. */
export function TtsSettings({ panel, draft, saved, ttsStatus, engines: { store, createPreview }, onChange }: Props): JSX.Element {
  const [choosingVoice, setChoosingVoice] = useState<VoicevoxEngine | "phonon">();
  /** How the last test of a voice went. */
  const [test, setTest] = useState<PanelMessage & { engine: ConfigurableEngine }>();
  const preview = useRef<TtsVoicePreview>();
  const preferences: EnginePreferences = { ...store.preferences, ...draft.engines };
  const options = ttsStatus.getOptions();
  const japanese = options.filter(({ language, automatic }) => language === "JP" && !automatic);
  const chosenIndex = japanese.findIndex(({ id }) => id === draft.providerId);
  useEffect(() => stopTest, []);

  function stopTest(): void {
    preview.current?.stop();
    preview.current = undefined;
  }
  /** Keeps changes to an engine until the shared save. Throws when a value is not valid. */
  function changeEngine(engine: ConfigurableEngine, values: object): void {
    const changed = validateEnginePreferences(engine, { ...preferences[engine], ...values });
    const { [engine]: _, ...others } = draft.engines;
    const same = !store.hasLoadError(engine) && !differs(effectiveEngine(engine, { ...preferences, [engine]: changed }), effectiveEngine(engine, store.preferences));
    stopTest(); setTest(undefined);
    onChange({ ...draft, engines: same ? others : { ...others, [engine]: changed } });
  }
  async function testVoice(engine: ConfigurableEngine): Promise<void> {
    stopTest();
    let playback: TtsVoicePreview | undefined;
    try {
      playback = createPreview(engine, preferences);
      preview.current = playback;
      setTest({ engine, text: "Playing a sample…" });
      await playback.play();
      if (preview.current === playback) setTest({ engine, text: "The sample has ended." });
    } catch (error) {
      if (!playback || preview.current === playback) setTest({ engine, text: errorText(error, "Could not play the sample."), error: true });
    } finally {
      if (playback && preview.current === playback) stopTest();
    }
  }

  function statusRow(option: EngineOption): SettingRowDefinition {
    const { id, editor, status, rechecking } = option;
    if (editor && draft.engines[editor]) {
      const missing = ttsStatus.setupError(id, preferences);
      const state = missing ? "not-configured" : "configured";
      const { icon, label } = ttsStatusDisplay[state];
      return {
        kind: "action", label: "Status", value: `${icon} ${missing ? label : "checked when you save"}`, note: missing, color: TTS_STATUS_COLORS[state],
        detail: "This engine has unsaved changes. It is checked when you save.",
      };
    }
    const { icon, label } = ttsStatusDisplay[status.state];
    return {
      kind: "action", label: "Status", value: `${icon} ${label}`, note: PLAIN_STATES.includes(status.state) ? undefined : status.detail,
      color: rechecking ? AUXILIARY_TEXT_COLOR : TTS_STATUS_COLORS[status.state],
      detail: rechecking ? "Checking again." : statusDetail(option), action: { hint: "check", run: () => void ttsStatus.recheck(id) },
    };
  }
  function testRow({ id }: EngineOption, engine: ConfigurableEngine): SettingRowDefinition {
    const missing = ttsStatus.playbackNotice ?? ttsStatus.setupError(id, preferences);
    if (missing) return { kind: "action", label: "Test voice", value: `▷ ${ttsStatus.playbackNotice ? "requires Windows" : "not configured"}`, color: AUXILIARY_TEXT_COLOR, detail: missing };
    const result = test?.engine === engine ? test : undefined;
    return {
      kind: "action", label: "Test voice", value: "▶ play sample", detail: result?.text ?? "Plays a sentence with the settings above, before you save them.",
      danger: result?.error, action: { hint: "play", run: () => void testVoice(engine) },
    };
  }
  function voiceRow(engine: VoicevoxEngine | "phonon", value: string, changed: boolean, detail: string): SettingRowDefinition {
    return { kind: "action", label: "Voice", value, changed, detail, action: { hint: "choose voice", run: () => { stopTest(); setChoosingVoice(engine); } } };
  }
  function textRow(engine: ConfigurableEngine, field: string, label: string, value: string, changed: boolean, detail: string): SettingRowDefinition {
    return {
      kind: "text", label, value, display: value || "Not set", changed, detail,
      normalize: (text) => text.trim(), onChange: (text) => changeEngine(engine, { [field]: text || undefined }),
    };
  }
  function voicevoxRows(engine: VoicevoxEngine): SettingRowDefinition[] {
    const { name, defaultEndpoint } = voicevoxEngines[engine];
    const now = effectiveVoicevox(preferences[engine], engine);
    const before = effectiveVoicevox(store.preferences[engine], engine);
    return [
      textRow(engine, "endpoint", "Endpoint", now.endpoint, now.endpoint !== before.endpoint, `The address of ${name}. Leave it empty for ${defaultEndpoint}.`),
      voiceRow(engine, voicevoxVoiceLabel(preferences[engine], engine), differs(now.voice, before.voice), `${name} has to run to list its voices.`),
      {
        kind: "choice", label: "Speed", value: `${now.speed.toFixed(1)}×`, changed: now.speed !== before.speed,
        detail: `From ${MIN_VOICEVOX_SPEED.toFixed(1)}× to ${MAX_VOICEVOX_SPEED.toFixed(1)}×.`,
        onStep: (step) => changeEngine(engine, { speed: Math.min(MAX_VOICEVOX_SPEED, Math.max(MIN_VOICEVOX_SPEED, (Math.round(now.speed * 10) + step) / 10)) }),
      },
    ];
  }
  function azureRows(): SettingRowDefinition[] {
    const now = effectiveAzure(preferences.azure);
    const before = effectiveAzure(store.preferences.azure);
    const key = process.env[AZURE_KEY_ENV]?.trim() ? "is set" : "not set";
    return [
      textRow("azure", "region", "Region", now.region, now.region !== before.region, `Such as japaneast. ${AZURE_KEY_ENV} ${key}.`),
      textRow("azure", "voice", "Voice", now.voice, now.voice !== before.voice, `A voice name from Azure. Leave it empty for ${DEFAULT_AZURE_VOICE}.`),
    ];
  }
  function phononRows(): SettingRowDefinition[] {
    const now = effectivePhonon(preferences.phonon);
    const before = effectivePhonon(store.preferences.phonon);
    return [
      textRow("phonon", "program", "Program", now.program, now.program !== before.program, `The path of ptts.exe. Leave it empty for ${DEFAULT_PHONON_PROGRAM} on your PATH.`),
      voiceRow("phonon", now.voice, now.voice !== before.voice, "Phonon has to be installed to list its voices."),
    ];
  }
  function engineRows(option: EngineOption): SettingRowDefinition[] {
    const { editor } = option;
    if (!editor) return [statusRow(option)];
    return [statusRow(option), ...(isVoicevoxEngine(editor) ? voicevoxRows(editor) : editor === "azure" ? azureRows() : phononRows()), testRow(option, editor)];
  }

  function chooseEngine(step: -1 | 1): void {
    const index = chosenIndex < 0 ? 0 : (chosenIndex + step + japanese.length) % japanese.length;
    stopTest(); setTest(undefined);
    onChange({ ...draft, providerId: japanese[index].id });
  }
  const chosen = japanese[chosenIndex];
  const chosenChanged = draft.providerId !== saved.providerId;
  // Their rows are not on the page, so the chosen engine tells about them.
  const otherChanged = japanese.filter(({ id, editor }) => id !== chosen?.id && editor && draft.engines[editor]).map(({ modelName }) => modelName);
  const inGroup = (group: string, rows: SettingRowDefinition[]): SettingRowDefinition[] => rows.map((row) => ({ ...row, group, inactive: !draft.enabled }));
  const rows: SettingRowDefinition[] = [
    {
      kind: "toggle", label: "Text-to-speech", value: draft.enabled, changed: draft.enabled !== saved.enabled,
      detail: ttsStatus.playbackNotice ?? "Speaks words and example sentences. P plays a word.",
      onChange: (enabled) => { stopTest(); onChange({ ...draft, enabled }); },
    },
    ...inGroup("Japanese", [
      {
        kind: "choice", label: "Engine", value: chosen?.modelName ?? "Choose an engine", changed: chosenChanged, onStep: chooseEngine,
        detail: chosen ? `${chosen.modelName} runs ${chosen.hosting === "local" ? "on this computer" : "in the cloud"}.${chosenChanged ? " It is used after you save." : ""}${otherChanged.length ? ` Also changed: ${otherChanged.join(", ")}.` : ""}`
          : ttsStatus.selectionNotice(draft.providerId) ?? "Choose an engine for Japanese.",
      },
      ...(chosen ? engineRows(chosen) : []),
    ]),
    ...options.filter(({ automatic }) => automatic).flatMap((option) => inGroup(`English  ${option.modelName}`, engineRows(option))),
  ];

  // The rows stay mounted behind the voices, so their selection survives.
  return <>
    <Box flexDirection="column" display={choosingVoice ? "none" : "flex"}>
      <SettingRowsPanel panel={{ ...panel, focused: panel.focused && !choosingVoice }} rows={rows} />
    </Box>
    {choosingVoice ? <TtsVoicePicker panel={panel} engine={choosingVoice} preferences={preferences} onClose={(values) => {
      if (values) changeEngine(choosingVoice, values);
      setChoosingVoice(undefined);
    }} /> : null}
  </>;
}
