import { useState } from "react";
import { Box, Text, useInput } from "ink";
import truncate from "cli-truncate";
import displayWidth from "string-width";
import type { TtsSettings } from "../../../data/db.js";
import { AZURE_SPEECH_JA_PROVIDER_ID, VOICEVOX_JA_PROVIDER_ID, WINDOWS_SAPI_JA_PROVIDER_ID } from "../../../tts/tts-catalog.js";
import { effectiveAzure, effectiveVoicevox, type ConfigurableEngine, type EnginePreferences } from "../../../tts/tts-engine-config.js";
import { checkedAge, ttsStatusDisplay, type TtsEngineStatusStore, type TtsStatus } from "../../../tts/tts-status.js";
import { HintBar, type KeyHint } from "../../components/hint-bar.js";
import { padCell } from "../../components/setting-rows.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, FOCUS_BAR_TEXT_COLOR, SELECTED_TEXT_COLOR } from "../../theme.js";
import { handlePanelKey, panelHints, type SettingsPanel } from "./settings-panel.js";
import type { TtsEngineEditing } from "./tts-engine-editor.js";

export type SettingsTtsStatus = Pick<TtsEngineStatusStore, "subscribe" | "getRevision" | "getOptions" | "read" | "recheck" | "selectionNotice" | "playbackNotice">;

const ttsColumnGap = "   ";
const ttsModelIndent = "    ";
const ttsInUseLabel = " in use";
const MIN_FULL_TTS_HEIGHT = 20;
const ttsFocusBackground: Record<TtsStatus["state"], string> = {
  ready: "#16c60c",
  configured: "#3a96dd",
  checking: "#767676",
  "not-configured": "#767676",
  unreachable: "#c50f1f",
  rejected: "#c50f1f",
  error: "#f9f1a5",
};

function engineVoiceLabel(id: string, width: number, preferences?: Readonly<EnginePreferences>): string {
  if (id === WINDOWS_SAPI_JA_PROVIDER_ID) return truncate("automatic", width);
  if (id === AZURE_SPEECH_JA_PROVIDER_ID && preferences) return truncate(effectiveAzure(preferences.azure).voice, width);
  if (id === VOICEVOX_JA_PROVIDER_ID && preferences) {
    const { voice, speed } = effectiveVoicevox(preferences.voicevox);
    const label = voice ? `${voice.character} · ${voice.style}` : "Choose voice…";
    const speedLabel = ` · ${speed.toFixed(1)}×`;
    const available = width - displayWidth(speedLabel);
    return available > 0 ? `${truncate(label, available)}${speedLabel}` : truncate(`${speed.toFixed(1)}×`, width);
  }
  return "—";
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
      else if (current) { onChange({ ...draft, providerId: focusedOption.id }); panel.setNotice(); }
    }
  });

  const ttsStatusWidth = displayWidth("○ not configured");
  const wideTtsTable = width >= 64;
  const inUseEngine = saved.enabled ? engineOptions.find(({ id }) => id === saved.providerId) : undefined;
  const inUseName = inUseEngine ? (inUseEngine.modelName ?? inUseEngine.label) + ttsInUseLabel : "";
  const preferredTtsNameWidth = Math.max(14, displayWidth(inUseName));
  const ttsModelSpace = width - ttsStatusWidth - ttsModelIndent.length;
  const ttsModelGapWidth = Math.max(1, Math.min(5, ttsModelSpace - preferredTtsNameWidth));
  const ttsNameWidth = Math.max(1, Math.min(preferredTtsNameWidth, ttsModelSpace - ttsModelGapWidth));
  const enginePreferences = engineEditing?.store.preferences;
  const ttsTableHeader = `${ttsModelIndent}${padCell("Model", ttsNameWidth)}${" ".repeat(ttsModelGapWidth)}${padCell("Status", ttsStatusWidth)}`;
  const hostingHeading = "Hosting";
  const maxTtsVoiceWidth = Math.min(31, width - displayWidth(ttsTableHeader + ttsColumnGap.repeat(2) + hostingHeading));
  const ttsVoices = wideTtsTable ? engineOptions.map(({ id }) => engineVoiceLabel(id, maxTtsVoiceWidth, enginePreferences)) : [];
  const ttsVoiceWidth = Math.max(displayWidth("Voice"), ...ttsVoices.map((voice) => displayWidth(voice)));
  const ttsToggleFocused = panelFocused && focusIndex === 0;
  const ttsToggleLine = `${ttsToggleFocused ? ">" : " "} Text-to-speech   ‹ ${draft.enabled ? "Enabled" : "Disabled"} ›`;
  const stagedEngine = draft.enabled && draft.providerId !== saved.providerId
    ? engineOptions.find(({ id }) => id === draft.providerId) : undefined;
  const stagedEngineName = stagedEngine?.modelName ?? stagedEngine?.label;
  const ttsPending = changed ? ` (${stagedEngineName ? `${stagedEngineName} ` : ""}pending save)` : "";
  const ttsPendingFits = displayWidth(ttsToggleLine + ttsPending) <= width;
  const focusedStatus = panelFocused && draft.enabled ? focusedOption?.status : undefined;
  const selectionNotice = ttsStatus.selectionNotice(draft.providerId);
  // The notice wraps so its advice stays readable; allow for words that move to the next line.
  const noticeExtraRows = selectionNotice ? Math.ceil(displayWidth(selectionNotice) / Math.max(1, width - 10)) - 1 : 0;
  const compactTts = height < MIN_FULL_TTS_HEIGHT + noticeExtraRows;
  let detailLine = "";
  let detailHint = "";
  if (focusedStatus && focusedOption) {
    const { icon, label } = ttsStatusDisplay[focusedStatus.state];
    const age = focusedStatus.checkedAt === undefined ? "" : ` · ${checkedAge(focusedStatus.checkedAt)}`;
    let detail = focusedStatus.detail ?? label;
    if (focusedStatus.state === "unreachable" && focusedOption.id === VOICEVOX_JA_PROVIDER_ID && enginePreferences) {
      const { endpoint } = effectiveVoicevox(enginePreferences.voicevox);
      if (endpoint && wideTtsTable) detail += ` at ${new URL(endpoint).origin}`;
      detailHint = "Is VOICEVOX running? Is the endpoint correct?";
    }
    detailLine = `${padCell(`${icon} ${detail}`, Math.max(1, width - 4 - displayWidth(age))).trimEnd()}${age}`;
    detailHint = focusedStatus.hints?.join(" ").trim() || detailHint;
    if (!wideTtsTable && !detailHint) {
      const hosting = ` · ${focusedOption.hosting}`;
      const voice = engineVoiceLabel(focusedOption.id, Math.max(1, width - 4 - displayWidth(hosting)), enginePreferences);
      detailHint = `${voice}${hosting}`;
    }
  }

  const hints: KeyHint[] = [["↑↓ choose", "↑↓"]];
  if (focusIndex === 0) hints.push("Space toggle");
  if (draft.enabled && focusedOption) {
    if (focusedOption.status.state !== "not-configured") hints.push("Enter use");
    if (engineEditing && focusedOption.editor) hints.push(["C configure", "C"]);
    hints.push("R recheck");
  }

  return <Box flexDirection="column">
    <Text inverse={ttsToggleFocused} color={ttsToggleFocused ? ACCENT_COLOR : undefined}
      backgroundColor={ttsToggleFocused ? FOCUS_BAR_TEXT_COLOR : undefined} wrap="truncate-end">
      {padCell(ttsToggleLine + (ttsPendingFits ? ttsPending : ""), width)}
    </Text>
    {changed && !ttsPendingFits ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{` ${ttsPending}`}</Text> : null}
    {compactTts ? null : <>
      <Text>{" "}</Text>
      <Text bold color={draft.enabled ? undefined : AUXILIARY_TEXT_COLOR}>  ENGINE</Text>
    </>}
    <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">
      {ttsTableHeader}
      {wideTtsTable ? `${ttsColumnGap}${padCell("Voice", ttsVoiceWidth)}${ttsColumnGap}${hostingHeading}` : ""}
    </Text>
    {engineOptions.map((option, index) => {
      const focused = draft.enabled && panelFocused && index + 1 === focusIndex;
      const inUse = option.id === inUseEngine?.id;
      const inUseLabel = inUse && ttsNameWidth > displayWidth(ttsInUseLabel) ? ttsInUseLabel : "";
      const modelName = truncate(option.modelName ?? option.label, ttsNameWidth - displayWidth(inUseLabel));
      const modelPadding = " ".repeat(ttsNameWidth - displayWidth(modelName + inUseLabel) + ttsModelGapWidth);
      const cursor = focused ? `>${ttsModelIndent.slice(1)}` : ttsModelIndent;
      const state = option.status.state;
      const { icon, label, color } = ttsStatusDisplay[state];
      const status = padCell(`${icon} ${label}`, ttsStatusWidth);
      const voiceAndHosting = wideTtsTable ? `${ttsColumnGap}${padCell(ttsVoices[index], ttsVoiceWidth)}${ttsColumnGap}${option.hosting}` : "";
      const rowPadding = focused ? " ".repeat(Math.max(0, width - displayWidth(cursor + modelName + inUseLabel + modelPadding + status + voiceAndHosting))) : "";
      // ANSI inverse swaps these colors, so the foreground becomes the bar.
      const focusText = state === "ready" || state === "configured" || state === "error" ? FOCUS_BAR_TEXT_COLOR : "#f2f2f2";
      return <Text key={option.id} wrap="truncate-end" inverse={focused}
        color={focused ? ttsFocusBackground[state] : draft.enabled ? undefined : AUXILIARY_TEXT_COLOR}
        backgroundColor={focused ? focusText : undefined}>
        {cursor}<Text bold={inUse}>{modelName}</Text>
        {inUseLabel && <Text color={!focused && draft.enabled ? SELECTED_TEXT_COLOR : undefined}>{inUseLabel}</Text>}
        {modelPadding}
        <Text color={!focused && draft.enabled ? color : undefined} dimColor={option.rechecking}>{status}</Text>
        {voiceAndHosting}{rowPadding}
      </Text>;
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
