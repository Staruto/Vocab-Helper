import { Fragment, useState } from "react";
import { Box, Text, useInput } from "ink";
import type { TtsSettings } from "../../../data/db.js";
import { WINDOWS_SAPI_JA_PROVIDER_ID, type TtsLanguage } from "../../../tts/tts-catalog.js";
import { effectiveAzure, effectivePhonon, effectiveVoicevox, isVoicevoxEngine, voicevoxEngines, type ConfigurableEngine, type EnginePreferences } from "../../../tts/tts-engine-config.js";
import { checkedAge, ttsStatusDisplay, type TtsEngineStatusStore, type TtsStatus } from "../../../tts/tts-status.js";
import { ChoiceRow } from "../../components/choice-row.js";
import { HintBar, type KeyHint } from "../../components/hint-bar.js";
import { displayWidth, padLine, truncate } from "../../text-layout.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, selectedRowTextColor, TTS_STATUS_COLORS } from "../../theme.js";
import { handlePanelKey, panelHints, type SettingsPanel } from "./settings-panel.js";
import type { TtsEngineEditing } from "./tts-engine-editor.js";

export type SettingsTtsStatus = Pick<TtsEngineStatusStore, "subscribe" | "getRevision" | "getOptions" | "read" | "recheck" | "selectionNotice" | "playbackNotice">;

const ttsColumnGap = "   ";
const ttsModelIndent = "    ";
const ttsInUseLabel = " in use";
/** The height that the full layout needs, without its engines. */
const MIN_FULL_TTS_HEIGHT = 17;
const languageNames: Record<TtsLanguage, string> = { JP: "Japanese", EN: "English" };

type EngineOption = ReturnType<SettingsTtsStatus["getOptions"]>[number];

/** Whether an engine speaks its language with these settings. */
export function engineInUse({ enabled, providerId }: TtsSettings, { id, automatic, status }: EngineOption): boolean {
  return enabled && (automatic ? status.state !== "not-configured" : id === providerId);
}

function engineVoiceLabel({ id, editor }: EngineOption, width: number, preferences?: Readonly<EnginePreferences>): string {
  if (id === WINDOWS_SAPI_JA_PROVIDER_ID) return truncate("automatic", width);
  if (!editor || !preferences) return "—";
  if (editor === "azure") return truncate(effectiveAzure(preferences.azure).voice, width);
  if (editor === "phonon") return truncate(effectivePhonon(preferences.phonon).voice, width);
  const { voice, speed } = effectiveVoicevox(preferences[editor], editor);
  const label = voice ? `${voice.character} · ${voice.style}` : "Choose voice…";
  const speedLabel = ` · ${speed.toFixed(1)}×`;
  const available = width - displayWidth(speedLabel);
  return available > 0 ? `${truncate(label, available)}${speedLabel}` : truncate(`${speed.toFixed(1)}×`, width);
}

export function configurationMessage(status: TtsStatus): string {
  return status.hints?.[0] ?? status.detail ?? "Check the engine configuration.";
}

type Props = {
  panel: SettingsPanel;
  draft: TtsSettings;
  saved: TtsSettings;
  changed: boolean;
  ttsStatus: SettingsTtsStatus;
  engineEditing?: TtsEngineEditing;
  onChange: (draft: TtsSettings) => void;
  onConfigure: (engine: ConfigurableEngine) => void;
};

/** The shell re-renders this section when an engine's status changes. */
export function TtsSettingsPanel({ panel, draft, saved, changed, ttsStatus, engineEditing, onChange, onConfigure }: Props): JSX.Element {
  const { width, height, focused: panelFocused } = panel;
  const [focusIndex, setFocusIndex] = useState(0);
  const engineOptions = ttsStatus.getOptions();
  const focusedOption = engineOptions[focusIndex - 1];

  useInput((input, key) => {
    if (!panelFocused || handlePanelKey(panel, input, key)) return;
    const plainKey = !key.ctrl && !key.meta ? input.toLowerCase() : "";
    if (key.upArrow) {
      if (focusIndex > 0) { setFocusIndex(focusIndex - 1); panel.setNotice(); } else panel.onTop();
    } else if (focusIndex === 0 && (input === " " || key.leftArrow || key.rightArrow || key.return)) {
      onChange({ ...draft, enabled: !draft.enabled });
      panel.setNotice();
    } else if (!draft.enabled) return;
    else if (key.downArrow) {
      setFocusIndex(Math.min(engineOptions.length, focusIndex + 1));
      panel.setNotice();
    } else if (!focusedOption) return;
    else if (engineEditing && focusedOption.editor && plainKey === "c") onConfigure(focusedOption.editor);
    else if (plainKey === "r") {
      panel.setNotice();
      void ttsStatus.recheck(focusedOption.id);
    } else if (key.return) {
      const current = ttsStatus.read(focusedOption.id)?.status;
      if (current?.state === "not-configured") panel.setNotice({ text: configurationMessage(current), tone: "hint" });
      else if (focusedOption.automatic) panel.setNotice({ text: `${focusedOption.modelName} always speaks ${languageNames[focusedOption.language]}.`, tone: "hint" });
      else if (current) { onChange({ ...draft, providerId: focusedOption.id }); panel.setNotice(); }
    }
  });

  const ttsStatusWidth = displayWidth("○ not configured");
  const wideTtsTable = width >= 64;
  const inUseNameWidths = engineOptions.filter((option) => engineInUse(saved, option)).map((option) => displayWidth((option.modelName ?? option.label) + ttsInUseLabel));
  const preferredTtsNameWidth = Math.max(14, ...inUseNameWidths);
  const ttsModelSpace = width - ttsStatusWidth - ttsModelIndent.length;
  const ttsModelGapWidth = Math.max(1, Math.min(5, ttsModelSpace - preferredTtsNameWidth));
  const ttsNameWidth = Math.max(1, Math.min(preferredTtsNameWidth, ttsModelSpace - ttsModelGapWidth));
  const enginePreferences = engineEditing?.store.preferences;
  const ttsTableHeader = `${ttsModelIndent}${padLine("Model", ttsNameWidth)}${" ".repeat(ttsModelGapWidth)}${padLine("Status", ttsStatusWidth)}`;
  const hostingHeading = "Hosting";
  const maxTtsVoiceWidth = Math.min(31, width - displayWidth(ttsTableHeader + ttsColumnGap.repeat(2) + hostingHeading));
  const ttsVoices = wideTtsTable ? engineOptions.map((option) => engineVoiceLabel(option, maxTtsVoiceWidth, enginePreferences)) : [];
  const ttsVoiceWidth = Math.max(displayWidth("Voice"), ...ttsVoices.map((voice) => displayWidth(voice)));
  const ttsToggleFocused = panelFocused && focusIndex === 0;
  const ttsToggleLine = `Text-to-speech   ‹ ${draft.enabled ? "Enabled" : "Disabled"} ›`;
  const stagedEngine = draft.enabled && draft.providerId !== saved.providerId
    ? engineOptions.find(({ id }) => id === draft.providerId) : undefined;
  const stagedEngineName = stagedEngine?.modelName ?? stagedEngine?.label;
  const ttsPending = changed ? ` (${stagedEngineName ? `${stagedEngineName} ` : ""}pending save)` : "";
  const ttsPendingFits = displayWidth(ttsToggleLine + ttsPending) + 2 <= width;
  const focusedStatus = panelFocused && draft.enabled ? focusedOption?.status : undefined;
  const selectionNotice = ttsStatus.selectionNotice(draft.providerId);
  // The notice wraps so its advice stays readable; allow for words that move to the next line.
  const noticeExtraRows = selectionNotice ? Math.ceil(displayWidth(selectionNotice) / Math.max(1, width - 10)) - 1 : 0;
  const startsLanguage = (index: number): boolean => index > 0 && engineOptions[index].language !== engineOptions[index - 1].language;
  const headingRows = 2 * engineOptions.filter((_, index) => startsLanguage(index)).length;
  const compactTts = height < MIN_FULL_TTS_HEIGHT + engineOptions.length + headingRows + noticeExtraRows;
  // A short terminal has no room for every engine: title and tabs, toggle, header, details, and hints take 10 rows.
  const noticeRows = (selectionNotice ? 1 + noticeExtraRows : 0) + (ttsStatus.playbackNotice ? 1 : 0) + (changed && !ttsPendingFits ? 1 : 0);
  const shownEngines = compactTts ? Math.min(engineOptions.length, Math.max(1, height - 10 - noticeRows)) : engineOptions.length;
  const firstEngine = Math.max(0, Math.min(focusIndex - 1 - Math.floor(shownEngines / 2), engineOptions.length - shownEngines));
  let detailLine = "";
  let detailHint = "";
  if (focusedStatus && focusedOption) {
    const { icon, label } = ttsStatusDisplay[focusedStatus.state];
    const age = focusedStatus.checkedAt === undefined ? "" : ` · ${checkedAge(focusedStatus.checkedAt)}`;
    let detail = focusedStatus.detail ?? label;
    if (focusedStatus.state === "unreachable" && focusedOption.editor && isVoicevoxEngine(focusedOption.editor) && enginePreferences) {
      const { endpoint } = effectiveVoicevox(enginePreferences[focusedOption.editor], focusedOption.editor);
      if (endpoint && wideTtsTable) detail += ` at ${new URL(endpoint).origin}`;
      detailHint = `Is ${voicevoxEngines[focusedOption.editor].name} running? Is the endpoint correct?`;
    }
    detailLine = `${padLine(`${icon} ${detail}`, Math.max(1, width - 4 - displayWidth(age))).trimEnd()}${age}`;
    detailHint = focusedStatus.hints?.join(" ").trim() || detailHint;
    if (!wideTtsTable && !detailHint) {
      const hosting = ` · ${focusedOption.hosting}`;
      const voice = engineVoiceLabel(focusedOption, Math.max(1, width - 4 - displayWidth(hosting)), enginePreferences);
      detailHint = `${voice}${hosting}`;
    }
  }

  const hints: KeyHint[] = [["↑↓ choose", "↑↓"]];
  if (focusIndex === 0) hints.push("Space toggle");
  if (draft.enabled && focusedOption) {
    if (focusedOption.status.state !== "not-configured" && !focusedOption.automatic) hints.push("Enter use");
    if (engineEditing && focusedOption.editor) hints.push(["C configure", "C"]);
    hints.push("R recheck");
  }

  const engineHeading = (language: TtsLanguage): JSX.Element =>
    <Text bold color={draft.enabled ? undefined : AUXILIARY_TEXT_COLOR}>{`  ${languageNames[language].toUpperCase()} ENGINE`}</Text>;

  return <Box flexDirection="column">
    <ChoiceRow text={ttsToggleLine + (ttsPendingFits ? ttsPending : "")} selected={ttsToggleFocused} width={width} />
    {changed && !ttsPendingFits ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{` ${ttsPending}`}</Text> : null}
    {compactTts ? null : <>
      <Text>{" "}</Text>
      {engineHeading(engineOptions[0].language)}
    </>}
    <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">
      {ttsTableHeader}
      {wideTtsTable ? `${ttsColumnGap}${padLine("Voice", ttsVoiceWidth)}${ttsColumnGap}${hostingHeading}` : ""}
    </Text>
    {engineOptions.map((option, index) => {
      if (index < firstEngine || index >= firstEngine + shownEngines) return null;
      const focused = draft.enabled && panelFocused && index + 1 === focusIndex;
      const inUse = engineInUse(saved, option);
      const inUseLabel = inUse && ttsNameWidth > displayWidth(ttsInUseLabel) ? ttsInUseLabel : "";
      const modelName = truncate(option.modelName ?? option.label, ttsNameWidth - displayWidth(inUseLabel));
      const modelPadding = " ".repeat(ttsNameWidth - displayWidth(modelName + inUseLabel) + ttsModelGapWidth);
      const cursor = focused ? `>${ttsModelIndent.slice(1)}` : ttsModelIndent;
      const state = option.status.state;
      const { icon, label } = ttsStatusDisplay[state];
      const statusColor = TTS_STATUS_COLORS[state];
      const status = padLine(`${icon} ${label}`, ttsStatusWidth);
      const voiceAndHosting = wideTtsTable ? `${ttsColumnGap}${padLine(ttsVoices[index], ttsVoiceWidth)}${ttsColumnGap}${option.hosting}` : "";
      const rowPadding = focused ? " ".repeat(Math.max(0, width - displayWidth(cursor + modelName + inUseLabel + modelPadding + status + voiceAndHosting))) : "";
      const row = <Text key={option.id} wrap="truncate-end" color={draft.enabled ? undefined : AUXILIARY_TEXT_COLOR} backgroundColor={focused ? SELECTED_ROW_COLOR : undefined}>
        <Text color={focused ? SELECTED_TEXT_COLOR : undefined}>{cursor}<Text bold={focused || inUse}>{modelName}</Text></Text>
        {inUseLabel && <Text color={draft.enabled ? SELECTED_TEXT_COLOR : undefined}>{inUseLabel}</Text>}
        {modelPadding}
        <Text color={focused ? selectedRowTextColor(statusColor) : draft.enabled ? statusColor : undefined} dimColor={option.rechecking}>{status}</Text>
        {voiceAndHosting}{rowPadding}
      </Text>;
      return startsLanguage(index) && !compactTts ? <Fragment key={option.id}><Text>{" "}</Text>{engineHeading(option.language)}{row}</Fragment> : row;
    })}
    {selectionNotice ? <Text color={AUXILIARY_TEXT_COLOR}>{selectionNotice}</Text> : null}
    {ttsStatus.playbackNotice ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{ttsStatus.playbackNotice}</Text> : null}
    {compactTts ? null : <Text>{" "}</Text>}
    {detailLine && <Text wrap="truncate-end">{`  ${detailLine}`}</Text>}
    {detailHint && <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{`  ${detailHint}`}</Text>}
    {compactTts ? null : <Text>{" "}</Text>}
    <HintBar hints={panelHints(panel, hints)} width={width} indent={2} />
  </Box>;
}
