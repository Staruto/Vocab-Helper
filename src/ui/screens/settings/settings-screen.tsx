import { useEffect, useRef, useState, useSyncExternalStore } from "react";
import { Box, Text, useInput } from "ink";
import type { VocabularyBackend } from "../../../data/backend.js";
import { type AppearanceSettings as Appearance, type MetadataAttribute, TagDataLossError, type TagTypeDraft, type TtsSettings, WorkbookDataLossError, type WorkbookAttributesDraft, type WorkbookRow, type WorkbookSettingsChanges } from "../../../data/db.js";
import { loadLabeledTextFile } from "../../../domain/import.js";
import { workbookTestTypes, type TestSettings as TestSettingsValues } from "../../../domain/questions.js";
import type { ConfigurableEngine, EnginePreferences } from "../../../tts/tts-engine-config.js";
import { ScrollRows } from "../../components/scroll-rows.js";
import { HintBar } from "../../components/hint-bar.js";
import { PageTitle } from "../../components/page-title.js";
import { ChoiceRow } from "../../components/choice-row.js";
import { CaretInputLine } from "../../components/text-input.js";
import { parseDailyGoalInput } from "../../display/workbook-display.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, ERROR_COLOR, SELECTED_TEXT_COLOR, SUCCESS_COLOR } from "../../theme.js";
import { useTerminalSize } from "../../use-terminal-size.js";
import { usableRows } from "../../viewport.js";
import { AppearanceSettings } from "./appearance-settings.js";
import { AttributeSettings } from "./attribute-settings-screen.js";
import { GeneralSettings, type GeneralSettingsDraft } from "./general-settings.js";
import { ImportSettings, type ImportSettingsDraft } from "./import-settings.js";
import { SETTINGS_SECTIONS, settingsTabLabel, settingsTabWindow, type SettingsSection } from "./settings-navigation.js";
import { differs, errorText, type SettingsNotice, type SettingsPanel } from "./settings-panel.js";
import { TagSettings } from "./tag-settings-screen.js";
import { TestSettings } from "./test-settings.js";
import { TtsSettings as TtsSettingsSection, type SettingsTtsEngines, type SettingsTtsStatus, type TtsSettingsDraft } from "./tts-settings.js";

type Props = {
  workbook: WorkbookRow; backend: VocabularyBackend; onCancel: () => void; onQuit: () => void;
  /** Opens with this section's settings focused, instead of the section row. */
  initialSection?: SettingsSection;
  ttsStatus: SettingsTtsStatus;
  ttsEngines: SettingsTtsEngines;
  savedTtsSettings: TtsSettings;
  /** `engines` are the ones whose own settings changed. */
  onTtsSettingsSaved: (settings: TtsSettings, previous: TtsSettings, engines: readonly ConfigurableEngine[]) => void;
};
type SettingsValues = {
  attributes: WorkbookAttributesDraft;
  types: TagTypeDraft[];
  import: ImportSettingsDraft;
  general: GeneralSettingsDraft;
  test: TestSettingsValues;
  appearance: Appearance;
  tts: TtsSettingsDraft;
};
const EXIT_CHOICES = ["Save changes", "Discard changes", "Continue editing"];
const noticeColors: Record<SettingsNotice["tone"], string> = { error: DANGER_COLOR, success: SUCCESS_COLOR, hint: AUXILIARY_TEXT_COLOR };
/** Title, rule, tabs, and message line. */
const SHELL_ROWS = 4;

function readValues(backend: VocabularyBackend, workbook: WorkbookRow, tts: TtsSettings): SettingsValues {
  return {
    attributes: { vocabularyLabel: workbook.vocabularyLabel, fields: workbook.metadataAttributes.filter((field) => field.role !== "vocabulary") },
    types: backend.listTagTypes(workbook.id).map((type) => ({ id: type.id, name: type.name, visible: type.visible, tags: type.tags.map((tag) => ({ id: tag.id, name: tag.name })) })),
    import: { path: workbook.importFilePath ?? "", ...workbook.importDefaults },
    general: { name: workbook.name, goal: workbook.dailyGoal?.toString() ?? "", longerWaits: workbook.longerWaits },
    test: workbook.testSettings,
    appearance: { tierColors: backend.getTierColorsEnabled(), tierSelection: backend.getTierSelectionEnabled(), listStars: backend.getListStarsEnabled(), listReviewMarks: backend.getListReviewMarksEnabled(), homepageProgress: backend.getWorkbookProgressEnabled() },
    tts: { enabled: tts.enabled, providerId: tts.providerId, engines: {} },
  };
}

export function SettingsScreen({ workbook, backend, initialSection, ttsStatus, ttsEngines, savedTtsSettings, onTtsSettingsSaved, onCancel, onQuit }: Props): JSX.Element {
  const { width, height } = useTerminalSize();
  const [sectionIndex, setSectionIndex] = useState(() => initialSection ? SETTINGS_SECTIONS.indexOf(initialSection) : 0);
  const section = SETTINGS_SECTIONS[sectionIndex];
  const [focus, setFocus] = useState<"sections" | "content">(initialSection ? "content" : "sections");
  const [mode, setMode] = useState<"edit" | "exit" | "destructive">("edit");
  const [choice, setChoice] = useState(0);
  const [confirm, setConfirm] = useState("");
  const [warnings, setWarnings] = useState<string[]>([]);
  const [notice, setNotice] = useState<SettingsNotice>();
  const [saving, setSaving] = useState(false);
  const request = useRef(0);
  const leaveAfterSave = useRef(false);
  const [saved, setSaved] = useState(() => readValues(backend, workbook, savedTtsSettings));
  const [draft, setDraft] = useState(saved);
  const change = (values: Partial<SettingsValues>) => setDraft((current) => ({ ...current, ...values }));
  useSyncExternalStore(ttsStatus.subscribe, ttsStatus.getRevision);
  const [, refreshCheckAge] = useState(0);
  useEffect(() => {
    if (section !== "TTS") return;
    const timer = setInterval(() => refreshCheckAge((value) => value + 1), 1_000);
    return () => clearInterval(timer);
  }, [section]);
  useEffect(() => () => { request.current += 1; }, []);

  const changed: Record<SettingsSection, boolean> = {
    General: differs(draft.general, saved.general),
    Attributes: differs(draft.attributes, saved.attributes),
    Tags: differs(draft.types, saved.types),
    Import: differs(draft.import, saved.import),
    Test: differs(draft.test, saved.test),
    Appearance: differs(draft.appearance, saved.appearance),
    TTS: differs(draft.tts, saved.tts),
  };
  const changedTabs = SETTINGS_SECTIONS.map((name) => changed[name]);
  const dirty = changedTabs.includes(true);

  function leave(): void {
    if (dirty) { setChoice(0); setMode("exit"); setNotice(undefined); }
    else onCancel();
  }
  function saveInPlace(): void {
    if (!dirty) { setNotice({ text: "No changes to save.", tone: "hint" }); return; }
    leaveAfterSave.current = false;
    void save();
  }
  /** Writes the settings of each changed engine to its own file. Returns the ones that are left when a file could not be written. */
  async function saveEngines(changes: Partial<EnginePreferences>): Promise<{ engines: Partial<EnginePreferences>; error?: unknown }> {
    const engines = { ...changes };
    try {
      for (const engine of Object.keys(changes) as ConfigurableEngine[]) {
        await ttsEngines.store.save(engine, changes[engine]!);
        delete engines[engine];
      }
      return { engines };
    } catch (error) { return { engines, error }; }
  }
  /** Validates every changed section, then writes them together. */
  async function save(confirmDataLoss = false): Promise<void> {
    const currentRequest = ++request.current;
    const changes: WorkbookSettingsChanges = {};
    let target: SettingsSection = section;
    setSaving(true); setNotice(undefined);
    try {
      const removalWarnings: string[] = [];
      if (changed.Attributes) {
        target = "Attributes"; changes.attributes = draft.attributes;
        removalWarnings.push(...backend.previewWorkbookAttributesUpdate(workbook.id, changes.attributes).populatedFields.map((field) => `${field.label}: ${field.valueCount} populated value(s)`));
      }
      if (changed.Tags) {
        target = "Tags"; changes.tags = { types: draft.types };
        removalWarnings.push(...backend.previewWorkbookTagsUpdate(workbook.id, changes.tags).removals.map((item) => `${item.typeName}${item.tagName ? ` / ${item.tagName}` : ""}: ${item.assignmentCount} assignment(s) across ${item.entryCount} entry/entries`));
      }
      if (changed.General) {
        target = "General";
        if (draft.general.name !== saved.general.name) changes.name = draft.general.name;
        if (draft.general.goal !== saved.general.goal) changes.dailyGoal = parseDailyGoalInput(draft.general.goal);
        if (draft.general.longerWaits !== saved.general.longerWaits) changes.longerWaits = draft.general.longerWaits;
      }
      if (changed.Import) {
        target = "Import";
        const { path, source, preserveTestData } = draft.import;
        changes.importDefaults = { source, preserveTestData };
        // A default file that has gone missing must not block the other settings.
        if (path !== saved.import.path) changes.importFilePath = path ? (await loadLabeledTextFile(path)).path : null;
      }
      if (currentRequest !== request.current) return;
      if (changed.Test) changes.test = draft.test;
      if (changed.Appearance) changes.appearance = draft.appearance;
      if (changed.TTS) {
        target = "TTS";
        const { engines, ...choice } = draft.tts;
        if (choice.enabled && choice.providerId !== saved.tts.providerId) {
          const option = ttsStatus.getOptions().find(({ id }) => id === choice.providerId);
          if (!option) throw new Error("Choose a supported TTS engine.");
          const missing = ttsStatus.setupError(option.id, { ...ttsEngines.store.preferences, ...engines });
          if (missing) throw new Error(`${option.modelName}: ${missing}`);
        }
        changes.tts = choice;
      }
      if (removalWarnings.length && !confirmDataLoss) {
        setWarnings(removalWarnings); setConfirm(""); setMode("destructive"); return;
      }
      const updated = backend.updateWorkbookSettingsSections(workbook.id, changes, confirmDataLoss);
      const left = await saveEngines(draft.tts.engines);
      if (changes.tts) onTtsSettingsSaved(changes.tts, saved.tts, (Object.keys(draft.tts.engines) as ConfigurableEngine[]).filter((engine) => !left.engines[engine]));
      if (leaveAfterSave.current && !left.error) { onCancel(); return; }
      const values = readValues(backend, updated, draft.tts);
      setSaved(values); setDraft({ ...values, tts: { ...values.tts, engines: left.engines } }); setConfirm(""); setMode("edit");
      if (left.error) { target = "TTS"; throw left.error; }
      setNotice({ text: "Saved.", tone: "success" });
    } catch (error) {
      if (currentRequest !== request.current) return;
      if (error instanceof WorkbookDataLossError) target = "Attributes";
      if (error instanceof TagDataLossError) target = "Tags";
      setSectionIndex(SETTINGS_SECTIONS.indexOf(target)); setFocus("content"); setMode("edit");
      setNotice({ text: errorText(error, "Could not save settings."), tone: "error" });
    } finally { if (currentRequest === request.current) setSaving(false); }
  }

  useInput((input, key) => {
    if (key.ctrl && input === "c") { request.current += 1; onQuit(); return; }
    if (saving) {
      if (key.escape) { request.current += 1; setSaving(false); setMode("edit"); }
      return;
    }
    if (mode === "exit") {
      if (key.escape) setMode("edit");
      else if (key.upArrow) setChoice((value) => (value + 2) % 3);
      else if (key.downArrow) setChoice((value) => (value + 1) % 3);
      else if (key.return) {
        if (choice === 0) { leaveAfterSave.current = true; void save(); }
        else if (choice === 1) onCancel();
        else setMode("edit");
      }
      return;
    }
    if (mode === "destructive") {
      if (key.escape) { setMode("edit"); setConfirm(""); setNotice(undefined); }
      else if (key.return) {
        if (confirm.trim().toLowerCase() === "yes") void save(true);
        else setNotice({ text: "Type yes to confirm data removal.", tone: "error" });
      }
      return;
    }
    if (focus === "content") return; // The open section handles its own keys.
    if (key.escape) leave();
    else if (key.ctrl && input === "s") saveInPlace();
    else if (key.leftArrow || key.rightArrow) {
      setSectionIndex((value) => (value + (key.leftArrow ? SETTINGS_SECTIONS.length - 1 : 1)) % SETTINGS_SECTIONS.length);
      setNotice(undefined);
    } else if (key.downArrow || key.return) setFocus("content");
  });

  const panel: SettingsPanel = {
    width, height, maxRows: usableRows(height) - SHELL_ROWS, dirty,
    focused: focus === "content" && mode === "edit" && !saving,
    onTop: () => setFocus("sections"), onBack: () => setFocus("sections"), save: saveInPlace, setNotice,
  };
  // Counted on the saved values, so unsaved items affect no words.
  function wordsWithField(field: MetadataAttribute): number {
    if (field.id === undefined) return 0;
    const fields = saved.attributes.fields.filter(({ id }) => id !== field.id);
    return backend.previewWorkbookAttributesUpdate(workbook.id, { ...saved.attributes, fields }).populatedFields[0]?.valueCount ?? 0;
  }
  function wordsWithTags(typeId: number | undefined, tagId?: number): number {
    if (typeId === undefined) return 0;
    const types = tagId === undefined ? saved.types.filter(({ id }) => id !== typeId)
      : saved.types.map((type) => ({ ...type, tags: type.tags.filter(({ id }) => id !== tagId) }));
    return backend.previewWorkbookTagsUpdate(workbook.id, { types }).removals[0]?.entryCount ?? 0;
  }
  function renderSection(): JSX.Element {
    switch (section) {
      case "General": return <GeneralSettings panel={panel} draft={draft.general} saved={saved.general} onChange={(general) => change({ general })} />;
      case "Attributes": return <AttributeSettings panel={panel} draft={draft.attributes} wordsWithField={wordsWithField} onChange={(attributes) => change({ attributes })} />;
      case "Tags": return <TagSettings panel={panel} types={draft.types} wordsWithTags={wordsWithTags} onChange={(types) => change({ types })} />;
      case "Import": return <ImportSettings panel={panel} draft={draft.import} saved={saved.import} onChange={(value) => change({ import: value })} />;
      case "Test": return <TestSettings panel={panel} types={workbookTestTypes(workbook)} hasGoal={Boolean(draft.general.goal.trim())} draft={draft.test} saved={saved.test} onChange={(test) => change({ test })} />;
      case "Appearance": return <AppearanceSettings panel={panel} draft={draft.appearance} saved={saved.appearance} onChange={(appearance) => change({ appearance })} />;
      case "TTS": return <TtsSettingsSection panel={panel} draft={draft.tts} saved={saved.tts} ttsStatus={ttsStatus} engines={ttsEngines} onChange={(tts) => change({ tts })} />;
    }
  }

  // Sections stay mounted behind prompts, so their selection survives.
  return <Box flexDirection="column" width={width}>
    {mode !== "edit" ? <Box flexDirection="column">
      <PageTitle text={mode === "exit" ? "Unsaved settings changes" : "Confirm data removal"} width={width} />
      <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{`Changed: ${SETTINGS_SECTIONS.filter((name) => changed[name]).join(", ")}`}</Text>
      <Text>{" "}</Text>
      {mode === "exit" ? EXIT_CHOICES.map((label, index) => <ChoiceRow key={label} text={label} selected={choice === index} width={width} />) : <>
        <Text color={AUXILIARY_TEXT_COLOR}>Saving will permanently remove:</Text>
        <ScrollRows rows={warnings.map((line, index) => ({ id: String(index), element: <Text color={ERROR_COLOR} wrap="truncate-end">{line}</Text> }))} maxRows={usableRows(height) - 7} width={width} active={!saving} />
        <CaretInputLine prefix="Type yes: " value={confirm} onChange={setConfirm} focus={!saving} width={width} inputKey="settings-confirm" />
      </>}
      <Text color={notice ? noticeColors[notice.tone] : AUXILIARY_TEXT_COLOR} wrap="truncate-end">{notice?.text || (saving ? "Validating settings..." : " ")}</Text>
      <HintBar hints={saving ? ["Esc cancel"] : [...(mode === "exit" ? [["↑↓ choose", "↑↓"] as const] : []), "Enter confirm", ["Esc continue editing", "Esc continue"]]} width={width} />
    </Box> : null}
    <Box flexDirection="column" display={mode === "edit" ? "flex" : "none"}>
      <PageTitle text={`Settings - ${saved.general.name}`} width={width} />
      <Text wrap="truncate-end">{settingsTabWindow(width, sectionIndex, changedTabs).map((index, position) => {
        const selected = index === sectionIndex;
        const active = selected && focus === "sections";
        return <Text key={index}>{position ? " " : ""}<Text inverse={selected} bold={active} color={active ? SELECTED_TEXT_COLOR : "white"}>{settingsTabLabel(index, changedTabs)}</Text></Text>;
      })}</Text>
      <Text color={ACCENT_COLOR} wrap="truncate-end">{"─".repeat(width)}</Text>
      <Text color={notice ? noticeColors[notice.tone] : AUXILIARY_TEXT_COLOR} wrap="truncate-end">{notice?.text ?? (saving ? "Validating settings..." : " ")}</Text>
      {renderSection()}
    </Box>
  </Box>;
}
