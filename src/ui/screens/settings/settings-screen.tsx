import React, { useEffect, useMemo, useRef, useState, useSyncExternalStore } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { VocabularyBackend } from "../../../data/backend.js";
import { MetadataAttribute, TagDataLossError, TagTypeDraft, type TtsSettings, WorkbookDataLossError, WorkbookRow, WorkbookSettingsChanges } from "../../../data/db.js";
import { loadLabeledTextFile } from "../../../domain/import.js";
import { SETTINGS_SECTIONS, settingsTabWindow, SettingsSection } from "./settings-navigation.js";
import { CaretInputLine } from "../../components/text-input.js";
import { parseDailyGoalInput } from "../../display/workbook-display.js";
import truncate from "cli-truncate";
import displayWidth from "string-width";
import { AZURE_SPEECH_JA_PROVIDER_ID, VOICEVOX_JA_PROVIDER_ID, WINDOWS_SAPI_JA_PROVIDER_ID, providerIdForEditor } from "../../../tts/tts-catalog.js";
import { effectiveAzure, effectiveVoicevox, type ConfigurableEngine, type EnginePreferences } from "../../../tts/tts-engine-config.js";
import { TtsEngineEditor, type TtsEngineEditing } from "./tts-engine-editor.js";
import { checkedAge, ttsStatusDisplay, type TtsEngineStatusStore, type TtsStatus } from "../../../tts/tts-status.js";

export type SettingsPanelControls = {
  focused: boolean;
  onTop: () => void;
  setNavigationHint: React.Dispatch<React.SetStateAction<string>>;
};
export type AttributeDraftControls = {
  vocabularyLabel: string; setVocabularyLabel: React.Dispatch<React.SetStateAction<string>>;
  fields: MetadataAttribute[]; setFields: React.Dispatch<React.SetStateAction<MetadataAttribute[]>>;
};
export type TagDraftControls = { types: TagTypeDraft[]; setTypes: React.Dispatch<React.SetStateAction<TagTypeDraft[]>> };
type Props = {
  workbook: WorkbookRow; backend: VocabularyBackend; onCancel: () => void; onQuit: () => void;
  ttsStatus: Pick<TtsEngineStatusStore, "subscribe" | "getRevision" | "getOptions" | "read" | "recheck" | "selectionNotice" | "playbackNotice">;
  savedTtsSettings: TtsSettings; onTtsSettingsSaved: (settings: TtsSettings) => void;
  ttsEngineEditing?: TtsEngineEditing;
  renderAttributes: (panel: SettingsPanelControls, draft: AttributeDraftControls, leave: () => void) => JSX.Element;
  renderTags: (panel: SettingsPanelControls, draft: TagDraftControls, leave: () => void) => JSX.Element;
};
const selectedColor = "#c5a8ff";
const auxiliary = "#8a8a8a";
const ttsColumnGap = "   ";
const ttsModelIndent = "    ";
const ttsInUseLabel = " in use";
const ttsFocusBackground: Record<TtsStatus["state"], string> = {
  ready: "#16c60c",
  configured: "#3a96dd",
  checking: "#767676",
  "not-configured": "#767676",
  unreachable: "#c50f1f",
  rejected: "#c50f1f",
  error: "#f9f1a5",
};

function padLine(text: string, width: number): string {
  const clipped = truncate(text, width);
  return `${clipped}${" ".repeat(Math.max(0, width - displayWidth(clipped)))}`;
}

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

function configurationMessage(status: TtsStatus): string {
  return status.hints?.[0] ?? status.detail ?? "Check the engine configuration.";
}

export function SettingsScreen({ workbook, backend, ttsStatus, savedTtsSettings, onTtsSettingsSaved, ttsEngineEditing, onCancel, onQuit, renderAttributes, renderTags }: Props): JSX.Element {
  const { stdout } = useStdout();
  const [width, setWidth] = useState(stdout?.columns ?? 80);
  const [sectionIndex, setSectionIndex] = useState(0);
  const section = SETTINGS_SECTIONS[sectionIndex];
  const [focus, setFocus] = useState<"sections" | "content">("sections");
  const [mode, setMode] = useState<"edit" | "exit" | "destructive">("edit");
  const [choice, setChoice] = useState(0);
  const [confirm, setConfirm] = useState("");
  const [warnings, setWarnings] = useState<string[]>([]);
  const [message, setMessage] = useState("");
  const [saving, setSaving] = useState(false);
  const [panelNavigationHint, setPanelNavigationHint] = useState("");
  const request = useRef(0);
  const initialFields = useMemo(() => workbook.metadataAttributes.filter((field) => field.role !== "vocabulary"), [workbook]);
  const initialTypes = useMemo<TagTypeDraft[]>(() => backend.listTagTypes(workbook.id).map((type) => ({ id: type.id, name: type.name, visible: type.visible, tags: type.tags.map((tag) => ({ id: tag.id, name: tag.name })) })), [backend, workbook.id]);
  const [vocabularyLabel, setVocabularyLabel] = useState(workbook.vocabularyLabel);
  const [fields, setFields] = useState(initialFields);
  const [types, setTypes] = useState(initialTypes);
  const [baseline, setBaseline] = useState(workbook);
  const [importPath, setImportPath] = useState(workbook.importFilePath ?? "");
  const [goal, setGoal] = useState(workbook.dailyGoal?.toString() ?? "");
  const [appearanceIndex, setAppearanceIndex] = useState(0);
  const [ttsDraft, setTtsDraft] = useState(savedTtsSettings);
  const [ttsFocusIndex, setTtsFocusIndex] = useState(0);
  const [editingEngine, setEditingEngine] = useState<ConfigurableEngine>();
  useSyncExternalStore(ttsStatus.subscribe, ttsStatus.getRevision);
  const [, refreshCheckAge] = useState(0);
  useEffect(() => {
    if (section !== "TTS") return;
    const timer = setInterval(() => refreshCheckAge((value) => value + 1), 1_000);
    return () => clearInterval(timer);
  }, [section]);
  const engineOptions = section === "TTS" ? ttsStatus.getOptions() : [];
  const focusedOption = engineOptions[ttsFocusIndex - 1];
  const [tierColors, setTierColors] = useState(() => backend.getTierColorsEnabled());
  const [progress, setProgress] = useState(() => backend.getWorkbookProgressEnabled());
  const attributeDirty = vocabularyLabel !== workbook.vocabularyLabel || JSON.stringify(fields) !== JSON.stringify(initialFields);
  const tagDirty = JSON.stringify(types) !== JSON.stringify(initialTypes);
  const pathDirty = importPath !== (baseline.importFilePath ?? "");
  const goalDirty = goal !== (baseline.dailyGoal?.toString() ?? "");
  const ttsDirty = ttsDraft.enabled !== savedTtsSettings.enabled || ttsDraft.providerId !== savedTtsSettings.providerId;
  const dirty = attributeDirty || tagDirty || pathDirty || goalDirty || ttsDirty;
  const contentFocused = focus === "content" && mode === "edit" && !saving;
  useEffect(() => {
    if (!stdout) return;
    const resize = () => setWidth(stdout.columns ?? 80);
    stdout.on("resize", resize);
    return () => { stdout.off("resize", resize); };
  }, [stdout]);
  useEffect(() => () => { request.current += 1; }, []);

  function leave(): void {
    if (dirty) { setChoice(0); setMode("exit"); setMessage(""); }
    else onCancel();
  }
  async function save(all: boolean, confirmDataLoss = false): Promise<void> {
    const currentRequest = ++request.current;
    const changes: WorkbookSettingsChanges = {};
    let target: SettingsSection = section;
    setSaving(true); setMessage("");
    try {
      const removalWarnings: string[] = [];
      if (all && attributeDirty) {
        target = "Attributes"; changes.attributes = { vocabularyLabel, fields };
        removalWarnings.push(...backend.previewWorkbookAttributesUpdate(workbook.id, changes.attributes).populatedFields.map((field) => `${field.label}: ${field.valueCount} populated value(s)`));
      }
      if (all && tagDirty) {
        target = "Tags"; changes.tags = { types };
        removalWarnings.push(...backend.previewWorkbookTagsUpdate(workbook.id, changes.tags).removals.map((item) => `${item.typeName}${item.tagName ? ` / ${item.tagName}` : ""}: ${item.assignmentCount} assignment(s) across ${item.entryCount} entry/entries`));
      }
      if ((all && goalDirty) || (!all && section === "Daily Goal")) {
        target = "Daily Goal"; changes.dailyGoal = parseDailyGoalInput(goal);
      }
      if ((all && pathDirty) || (!all && section === "Import")) {
        target = "Import";
        changes.importFilePath = importPath.trim() ? (await loadLabeledTextFile(importPath.trim())).path : null;
      }
      if (currentRequest !== request.current) return;
      if (all && ttsDirty) {
        target = "TTS";
        if (ttsDraft.enabled && ttsDraft.providerId !== savedTtsSettings.providerId) {
          const current = ttsStatus.read(ttsDraft.providerId)?.status;
          if (!current) throw new Error("Choose a supported TTS engine.");
          if (current.state === "not-configured") throw new Error(configurationMessage(current));
        }
        changes.tts = ttsDraft;
      }
      if (removalWarnings.length && !confirmDataLoss) {
        setWarnings(removalWarnings); setConfirm(""); setMode("destructive"); return;
      }
      const updated = backend.updateWorkbookSettingsSections(workbook.id, changes, confirmDataLoss);
      if (changes.tts) onTtsSettingsSaved(changes.tts);
      if (all) { onCancel(); return; }
      setBaseline(updated);
      if (section === "Import") setImportPath(updated.importFilePath ?? "");
      else setGoal(updated.dailyGoal?.toString() ?? "");
      setMessage("Saved.");
    } catch (error) {
      if (currentRequest !== request.current) return;
      if (error instanceof WorkbookDataLossError) target = "Attributes";
      if (error instanceof TagDataLossError) target = "Tags";
      setSectionIndex(SETTINGS_SECTIONS.indexOf(target)); setFocus("content"); setMode("edit");
      setMessage(error instanceof Error ? error.message : "Could not save settings.");
    } finally { if (currentRequest === request.current) setSaving(false); }
  }
  useInput((input, key) => {
    if (editingEngine) return;
    if (key.ctrl && input === "c") { request.current += 1; onQuit(); return; }
    if (saving) {
      if (key.escape) { request.current += 1; setSaving(false); setMode("edit"); }
      return;
    }
    if (mode === "exit") {
      if (key.escape) { setMode("edit"); return; }
      if (key.upArrow) setChoice((value) => (value + 2) % 3);
      else if (key.downArrow) setChoice((value) => (value + 1) % 3);
      else if (key.return) { if (choice === 0) void save(true); else if (choice === 1) onCancel(); else setMode("edit"); }
      return;
    }
    if (mode === "destructive") {
      if (key.escape) { setMode("edit"); setConfirm(""); return; }
      if (key.return) { if (confirm.trim().toLowerCase() === "yes") void save(true, true); else setMessage("Type yes to confirm data removal."); }
      return;
    }
    if (focus === "sections") {
      if (key.escape) leave();
      else if (key.leftArrow || key.rightArrow) {
        setSectionIndex((value) => (value + (key.leftArrow ? SETTINGS_SECTIONS.length - 1 : 1)) % SETTINGS_SECTIONS.length);
        setAppearanceIndex(0);
        setMessage("");
      } else if (key.downArrow || key.return) {
        if (section === "TTS") setTtsFocusIndex(0);
        setFocus("content");
      }
      return;
    }
    if (section === "Attributes" || section === "Tags") return;
    if (key.escape) { leave(); return; }
    if (key.upArrow) {
      if (section === "Appearance" && appearanceIndex > 0) setAppearanceIndex((value) => value - 1);
      else if (section === "TTS" && ttsFocusIndex > 0) { setTtsFocusIndex((value) => value - 1); setMessage(""); }
      else setFocus("sections");
      return;
    }
    if (section === "Appearance") {
      if (key.downArrow) setAppearanceIndex(1);
      else if (input === " ") {
        if (appearanceIndex === 0) setTierColors(backend.setTierColorsEnabled(!tierColors));
        else setProgress(backend.setWorkbookProgressEnabled(!progress));
      }
    } else if (section === "TTS") {
      if (ttsFocusIndex === 0 && (key.leftArrow || key.rightArrow || key.return)) {
        setTtsDraft((draft) => ({ ...draft, enabled: !draft.enabled }));
        setMessage("");
      } else if (key.downArrow && ttsDraft.enabled) {
        setTtsFocusIndex((value) => Math.min(engineOptions.length, value + 1));
        setMessage("");
      } else if (ttsDraft.enabled && focusedOption) {
        if (ttsEngineEditing && focusedOption.editor && !key.ctrl && !key.meta && input.toLowerCase() === "c") {
          setEditingEngine(focusedOption.editor);
        } else if (!key.ctrl && !key.meta && input.toLowerCase() === "r") {
          setMessage("");
          void ttsStatus.recheck(focusedOption.id);
        } else if (key.return) {
          const current = ttsStatus.read(focusedOption.id)?.status;
          if (current?.state === "not-configured") setMessage(configurationMessage(current));
          else if (current) { setTtsDraft((draft) => ({ ...draft, providerId: focusedOption.id })); setMessage(""); }
        }
      }
    } else {
      if (key.ctrl && input === "u") { section === "Import" ? setImportPath("") : setGoal(""); setMessage(""); }
      else if (key.return) void save(false);
    }
  });
  const panel: SettingsPanelControls = { focused: contentFocused, onTop: () => setFocus("sections"), setNavigationHint: setPanelNavigationHint };
  const tabs = settingsTabWindow(width, sectionIndex);
  const ttsStatusWidth = displayWidth("○ not configured");
  const wideTtsTable = width >= 64;
  const inUseEngine = savedTtsSettings.enabled ? engineOptions.find(({ id }) => id === savedTtsSettings.providerId) : undefined;
  const inUseName = inUseEngine ? (inUseEngine.modelName ?? inUseEngine.label) + ttsInUseLabel : "";
  const preferredTtsNameWidth = Math.max(14, displayWidth(inUseName));
  const ttsModelSpace = width - ttsStatusWidth - ttsModelIndent.length;
  const ttsModelGapWidth = Math.max(1, Math.min(5, ttsModelSpace - preferredTtsNameWidth));
  const ttsNameWidth = Math.max(1, Math.min(preferredTtsNameWidth, ttsModelSpace - ttsModelGapWidth));
  const enginePreferences = ttsEngineEditing?.store.preferences;
  const ttsTableHeader = `${ttsModelIndent}${padLine("Model", ttsNameWidth)}${" ".repeat(ttsModelGapWidth)}${padLine("Status", ttsStatusWidth)}`;
  const hostingHeading = "Hosting";
  const maxTtsVoiceWidth = Math.min(31, width - displayWidth(ttsTableHeader + ttsColumnGap.repeat(2) + hostingHeading));
  const ttsVoices = wideTtsTable ? engineOptions.map(({ id }) => engineVoiceLabel(id, maxTtsVoiceWidth, enginePreferences)) : [];
  const ttsVoiceWidth = Math.max(displayWidth("Voice"), ...ttsVoices.map((voice) => displayWidth(voice)));
  const ttsToggleFocused = contentFocused && ttsFocusIndex === 0;
  const ttsToggleLine = `${ttsToggleFocused ? ">" : " "} Text-to-speech   ‹ ${ttsDraft.enabled ? "Enabled" : "Disabled"} ›`;
  const stagedEngine = ttsDraft.enabled && ttsDraft.providerId !== savedTtsSettings.providerId
    ? engineOptions.find(({ id }) => id === ttsDraft.providerId) : undefined;
  const stagedEngineName = stagedEngine?.modelName ?? stagedEngine?.label;
  const ttsPending = ttsDirty ? ` (${stagedEngineName ? `${stagedEngineName} ` : ""}pending save)` : "";
  const ttsPendingFits = displayWidth(ttsToggleLine + ttsPending) <= width;
  const focusedStatus = contentFocused && ttsDraft.enabled ? focusedOption?.status : undefined;
  const selectionNotice = section === "TTS" ? ttsStatus.selectionNotice(ttsDraft.providerId) : undefined;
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
    detailLine = `${padLine(`${icon} ${detail}`, Math.max(1, width - 4 - displayWidth(age))).trimEnd()}${age}`;
    detailHint = focusedStatus.hints?.join(" ").trim() || detailHint;
    if (!wideTtsTable && !detailHint) {
      const hosting = ` · ${focusedOption.hosting}`;
      const voice = engineVoiceLabel(focusedOption.id, Math.max(1, width - 4 - displayWidth(hosting)), enginePreferences);
      detailHint = `${voice}${hosting}`;
    }
  }

  const navigationHints: string[] = [];
  if (focus === "sections") {
    navigationHints.push("←/→ sections", "↓/Enter settings", "Esc leave");
  }
  else if (focus === "content" && panelNavigationHint && section !== "TTS") {
    navigationHints.push(panelNavigationHint);
  } else {
    if (section === "Import" || section === "Daily Goal") {
      navigationHints.push("Enter saves", "Ctrl+U clears");
    }
    if (section === "Appearance") {
      navigationHints.push("↑↓ select", "Space toggles");
    }
    if (section === "TTS") {
      const compact = width < 64;
      navigationHints.push(compact ? "↑↓" : "↑↓ select");
      if (ttsFocusIndex === 0) navigationHints.push(compact ? "←/→ toggle" : "←/→/Enter toggle");
      if (ttsDraft.enabled && focusedOption) {
        if (focusedOption.status.state !== "not-configured") navigationHints.push("Enter use");
        if (ttsEngineEditing && focusedOption.editor) navigationHints.push(compact ? "C" : "C configure");
        navigationHints.push("R recheck");
      }
    }
    navigationHints.push(section === "TTS" && width < 64 ? "Esc" : "Esc leave");
  }

  if (editingEngine && ttsEngineEditing) {
    const id = providerIdForEditor(editingEngine);
    return <TtsEngineEditor engine={editingEngine} width={width} editing={ttsEngineEditing}
      status={ttsStatus.read(id)?.status} inUse={savedTtsSettings.enabled && savedTtsSettings.providerId === id}
      playbackNotice={ttsStatus.playbackNotice} onQuit={onQuit} onClose={(saved) => {
      setEditingEngine(undefined);
      if (saved) setMessage("Saved.");
    }} />;
  }

  return <Box flexDirection="column" width={width}>
    <Box flexDirection="column" display={mode === "edit" ? "none" : "flex"}>
      <Box justifyContent='center'><Text color="cyan" bold>{mode === "exit" ? "Unsaved settings changes" : "Confirm data removal"}</Text></Box>
      <Text color={auxiliary}>Choose what to do with your staged changes.</Text>
      <Text>{" "}</Text>
    {mode === "exit" ? ["Save changes", "Discard changes", "Continue editing"].map((label, index) => <Text key={label} inverse={choice === index}>{padLine(`${index === choice ? ">" : " "} ${label}`, width)}</Text>) : <>
      <Text color={auxiliary}>Saving will permanently remove:</Text>
      {warnings.map((line, index) => <Text key={index} color="red" wrap="truncate-end">{line}</Text>)}
      <CaretInputLine prefix="Type yes: " value={confirm} onChange={setConfirm} focus={mode === "destructive" && !saving} width={width} inputKey="settings-confirm" />
    </>}
    <Text color="red" wrap="truncate-end">{message || " "}</Text>
    <Text color={auxiliary} wrap="truncate-end">{saving ? "Validating settings... Esc cancels" : mode === "exit" ? "↑↓ select | Enter confirm | Esc continue editing" : "Enter confirm | Esc continue editing"}</Text>
    </Box>
    <Box flexDirection="column" display={mode === "edit" ? "flex" : "none"}>
    <Box justifyContent="center"><Text color="cyan" bold wrap="truncate-end">{`Settings - ${workbook.name}`}</Text></Box>
    <Text color={selectedColor} wrap="truncate-end">{"─".repeat(width)}</Text>
    <Text wrap="truncate-end"><Text color={selectedColor} bold>Settings</Text>{"   "}{tabs.map((index, position) => <Text key={index}>{position ? "   " : ""}<Text inverse={index === sectionIndex} color={index === sectionIndex && focus === "sections" ? selectedColor : "white"} bold = {index === sectionIndex && focus === "sections"}>{index === sectionIndex ? ` ${SETTINGS_SECTIONS[index]} ` : SETTINGS_SECTIONS[index]}</Text></Text>)}</Text>
    <Text color={message === "Saved." ? "green" : "red"} wrap="truncate-end">{message || (saving ? "Validating settings..." : " ")}</Text>
    {section === "Attributes" ? renderAttributes(panel, { vocabularyLabel, setVocabularyLabel, fields, setFields }, leave) : null}
    {section === "Tags" ? renderTags(panel, { types, setTypes }, leave) : null}
      {section === "Import" ? (
        <Box flexDirection="column">
          <CaretInputLine
            prefix="  Default import file (UTF-8 .txt): "
            value={importPath}
            onChange={(value) => { setImportPath(value); setMessage(""); }}
            focus={contentFocused}
            width={width}
            inputKey="settings-import"
          />
        </Box>
      ) : null}
    {section === "Daily Goal" ? <Box flexDirection="column"><CaretInputLine prefix="  Daily goal (Words per day): " value={goal} onChange={(value) => { setGoal(value); setMessage(""); }} focus={contentFocused} width={width} inputKey="settings-goal" /></Box> : null}
    {section === "Appearance" ? <Box flexDirection="column">{[{ label: "Tier colors", enabled: tierColors }, { label: "Workbook homepage progress", enabled: progress }].map((option, index) => <Text key={option.label} wrap="truncate-end" color={contentFocused && index === appearanceIndex ? selectedColor : option.enabled ? "green" : auxiliary}>{`${contentFocused && index === appearanceIndex ? ">" : " "} [${option.enabled ? "●" : " "}] ${option.label}`}</Text>)}</Box> : null}
    {section === "TTS" ? <Box flexDirection="column">
      <Text inverse={ttsToggleFocused} color={ttsToggleFocused ? "#b4a0ff" : undefined}
        backgroundColor={ttsToggleFocused ? "#0c0c0c" : undefined} wrap="truncate-end">
        {padLine(ttsToggleLine + (ttsPendingFits ? ttsPending : ""), width)}
      </Text>
      {ttsDirty && !ttsPendingFits ? <Text color={auxiliary} wrap="truncate-end">{` ${ttsPending}`}</Text> : null}
      <Text>{" "}</Text>
      <Text bold color={ttsDraft.enabled ? undefined : auxiliary}>  ENGINE</Text>
      <Text color={auxiliary} wrap="truncate-end">
        {ttsTableHeader}
        {wideTtsTable ? `${ttsColumnGap}${padLine("Voice", ttsVoiceWidth)}${ttsColumnGap}${hostingHeading}` : ""}
      </Text>
      {engineOptions.map((option, index) => {
        const focused = ttsDraft.enabled && contentFocused && index + 1 === ttsFocusIndex;
        const inUse = option.id === inUseEngine?.id;
        const inUseLabel = inUse && ttsNameWidth > displayWidth(ttsInUseLabel) ? ttsInUseLabel : "";
        const modelName = truncate(option.modelName ?? option.label, ttsNameWidth - displayWidth(inUseLabel));
        const modelPadding = " ".repeat(ttsNameWidth - displayWidth(modelName + inUseLabel) + ttsModelGapWidth);
        const cursor = focused ? `>${ttsModelIndent.slice(1)}` : ttsModelIndent;
        const state = option.status.state;
        const { icon, label, color } = ttsStatusDisplay[state];
        const status = padLine(`${icon} ${label}`, ttsStatusWidth);
        const voiceAndHosting = wideTtsTable ? `${ttsColumnGap}${padLine(ttsVoices[index], ttsVoiceWidth)}${ttsColumnGap}${option.hosting}` : "";
        const rowPadding = focused ? " ".repeat(Math.max(0, width - displayWidth(cursor + modelName + inUseLabel + modelPadding + status + voiceAndHosting))) : "";
        // ANSI inverse swaps these colors, so the foreground becomes the bar.
        const focusText = state === "ready" || state === "configured" || state === "error" ? "#0c0c0c" : "#f2f2f2";
        return <Text key={option.id} wrap="truncate-end" inverse={focused}
          color={focused ? ttsFocusBackground[state] : ttsDraft.enabled ? undefined : auxiliary}
          backgroundColor={focused ? focusText : undefined}>
          {cursor}<Text bold={inUse}>{modelName}</Text>
          {inUseLabel && <Text color={!focused && ttsDraft.enabled ? selectedColor : undefined}>{inUseLabel}</Text>}
          {modelPadding}
          <Text color={!focused && ttsDraft.enabled ? color : undefined} dimColor={option.rechecking}>{status}</Text>
          {voiceAndHosting}{rowPadding}
        </Text>;
      })}
      {selectionNotice ? <Text color={auxiliary}>{selectionNotice}</Text> : null}
      {ttsStatus.playbackNotice ? <Text color={auxiliary} wrap="truncate-end">{ttsStatus.playbackNotice}</Text> : null}
      <Text>{" "}</Text>
      {detailLine && <Text  wrap="truncate-end">{`  ${detailLine}`}</Text>}
      {detailHint && <Text color={auxiliary} wrap="truncate-end">{`  ${detailHint}`}</Text>}
      <Text>{" "}</Text>
      <Text bold>  CACHE (Experimental)</Text>
      <Text color={auxiliary} wrap="truncate-end">{"    Cache audio    ‹ Enabled ›"}</Text>
      <Text color={auxiliary} wrap="truncate-end">{"    Used           —"}</Text>
    </Box> : null}
    <Text>{" "}</Text><Text color={auxiliary} wrap="truncate-end">{navigationHints.join(" | ")}</Text>
    </Box>
  </Box>;
}
