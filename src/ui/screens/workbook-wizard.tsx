import { useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import { isActiveAttribute, createPresetAttributes } from "../../domain/attributes.js";
import { LANGUAGE_PRESET_DEFINITIONS, MeaningAttribute, MetadataAttribute, VocabularyKind, WorkbookConfigurationInput, WorkbookDataLossError, WorkbookRow } from "../../data/db.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { CaretInputLine } from "../components/text-input.js";
import { backend } from "../services.js";
import { padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, ERROR_COLOR, HIGHLIGHT_COLOR, SELECTED_TEXT_COLOR, SUCCESS_COLOR } from "../theme.js";
import { AttributeRowText } from "../components/attribute-row-text.js";
import { ScrollRows } from "../components/scroll-rows.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { firstVisibleIndex, moreIndicator, usableRows } from "../viewport.js";

const MIN_FULL_HEIGHT = 20;

type LanguagePreset = { code: string; label: string };
const LANGUAGE_PRESETS: LanguagePreset[] = [
  { code: "JP", label: "Japanese" },
  { code: "EN", label: "English" },
  { code: "ZH", label: "Chinese" },
  { code: "KO", label: "Korean" },
  { code: "ES", label: "Spanish" },
  { code: "FR", label: "French" },
  { code: "DE", label: "German" },
];
const VOCABULARY_TYPES: Array<{ kind: VocabularyKind; code: string | null; label: string }> = [
  ...LANGUAGE_PRESETS.map((item) => ({ kind: "preset_language" as const, code: item.code, label: `${item.label} (${item.code})` })),
  { kind: "other_language", code: null, label: "Other Language" },
  { kind: "non_language", code: null, label: "Not a Language" },
];

type CreateStage = "name" | "type" | "label" | "preset" | "pos" | "tags" | "meaning-count" | "meaning" | "attributes" | "confirm" | "destructive-confirm";

function stageDescription(stage: CreateStage, existing: boolean): string {
  switch (stage) {
    case "name": return `Enter a name for the ${existing ? "workbook" : "new workbook"}.`;
    case "type": return existing ? "The vocabulary type is fixed after workbook creation." : "Choose a vocabulary type. This selection is required.";
    case "label": return "Choose the label users will see for vocabulary entries. You can edit the default.";
    case "preset": return "Select exclusive attributes to be active or inactive. You can change them later in Settings.";
    case "pos": return "Choose whether to add the Part of Speech tag type and its preset tags. After creation, manage it in Settings.";
    case "tags": return "Review and customize the Part of Speech tags for this workbook.";
    case "meaning-count": return "Choose how many meaning fields each vocabulary entry will have.";
    case "meaning": return "Name each meaning field. Use a language preset or type your own label.";
    case "attributes": return "Add any custom fields you want to store. Language preset fields are managed separately.";
    case "confirm": return `Review the workbook configuration before ${existing ? "saving" : "creating"} it.`;
    case "destructive-confirm": return "This change will permanently remove stored field values. Type yes to confirm.";
  }
}

const LIST_HINTS: readonly KeyHint[] = [["↑↓ choose", "↑↓"], "Ctrl+A add", "Ctrl+R rename", "Del delete"];

/** The keys that work right now. Left and Right move the caret instead of changing questions while there is text. */
function stageHints(stage: CreateStage, { existing, editingItem, typing }: { existing: boolean; editingItem: boolean; typing: boolean }): KeyHint[] {
  if (editingItem) return ["Enter keep", "Esc cancel setup"];
  const move: KeyHint[] = [...(typing ? [] : [["←→ questions", "←→"] as const]), "Enter next", "Esc cancel"];
  switch (stage) {
    case "name": return ["Enter next", "Esc cancel"];
    case "type": return existing ? move : [["↑↓ choose", "↑↓"], ...move];
    case "preset": return [["↑↓ choose", "↑↓"], "Tab on/off", ["Space show/hide", "Space show"], "Ctrl+R rename", ...move];
    case "pos": return [["↑↓/Space toggle", "Space toggle"], ...move];
    case "tags": case "attributes": return [...LIST_HINTS, ...move];
    case "meaning-count": return ["↑↓ change", ...move];
    case "meaning": return [["↑↓ choose preset", "↑↓ preset"], ...move];
    case "confirm": return ["← back", existing ? "Enter save" : "Enter create", "Esc cancel"];
    case "destructive-confirm": return ["Enter confirm", "Esc cancel"];
    default: return move;
  }
}

export function WorkbookWizard({ existingWorkbook, onSave, onCancel, onQuit }: { existingWorkbook?: WorkbookRow; onSave: (input: WorkbookConfigurationInput, confirmDataLoss: boolean) => void; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { width, height } = useTerminalSize();
  const compact = height < MIN_FULL_HEIGHT;
  const contentRows = usableRows(height) - (compact ? 4 : 7); // Title, description, error, footer, and optional blank rows.
  const [stage, setStage] = useState<CreateStage>("name");
  const [history, setHistory] = useState<CreateStage[]>([]);
  const initialTypeIndex = existingWorkbook ? Math.max(0, VOCABULARY_TYPES.findIndex((item) => item.kind === existingWorkbook.vocabularyKind && item.code === existingWorkbook.vocabularyLanguageCode)) : 0;
  const [name, setName] = useState(existingWorkbook?.name ?? "");
  const [typeIndex, setTypeIndex] = useState(initialTypeIndex);
  const [vocabularyLabel, setVocabularyLabel] = useState(existingWorkbook?.vocabularyLabel ?? "");
  const [presetAttributes, setPresetAttributes] = useState<MetadataAttribute[]>(() => existingWorkbook?.metadataAttributes.filter((field) => Boolean(field.presetKey)) ?? createPresetAttributes(VOCABULARY_TYPES[initialTypeIndex].code));
  const [presetLanguage, setPresetLanguage] = useState(VOCABULARY_TYPES[initialTypeIndex].code);
  const existingTagTypes = useMemo(() => existingWorkbook ? backend.listTagTypes(existingWorkbook.id) : [], [existingWorkbook]);
  const [addPosType, setAddPosType] = useState(() => existingWorkbook ? existingTagTypes.some((type) => type.name.toLocaleLowerCase() === "part of speech") : true);
  const [tags, setTags] = useState<Array<{ id?: number; name: string }>>(() => existingTagTypes.find((type) => type.name.toLocaleLowerCase() === "part of speech")?.tags ?? []);
  const [meaningCount, setMeaningCount] = useState(existingWorkbook?.meaningAttributes.length ?? 1);
  const [meanings, setMeanings] = useState<MeaningAttribute[]>(existingWorkbook?.meaningAttributes ?? [{ position: 1, label: "Primary Meaning", languageCode: null }]);
  const [meaningIndex, setMeaningIndex] = useState(0);
  const [meaningPalette, setMeaningPalette] = useState<number | null>(null);
  const [attributes, setAttributes] = useState<MetadataAttribute[]>(() => existingWorkbook?.metadataAttributes.filter((item) => item.role === "optional" && !item.presetKey) ?? []);
  const [selected, setSelected] = useState(0);
  const [editAction, setEditAction] = useState<"none" | "add" | "rename">("none");
  const [editBuffer, setEditBuffer] = useState("");
  const [error, setError] = useState("");
  const [confirmBuffer, setConfirmBuffer] = useState("");
  const [pendingConfiguration, setPendingConfiguration] = useState<WorkbookConfigurationInput | null>(null);
  const [destructiveFields, setDestructiveFields] = useState<Array<{ label: string; valueCount: number }>>([]);
  const selectedType = VOCABULARY_TYPES[typeIndex];
  const presetDefinition = selectedType.code ? LANGUAGE_PRESET_DEFINITIONS[selectedType.code] : undefined;

  const activeTextValue = stage === "destructive-confirm"
    ? confirmBuffer
    : editAction !== "none"
      ? editBuffer
      : stage === "name"
        ? name
        : stage === "label"
          ? vocabularyLabel
          : stage === "meaning"
            ? meanings[meaningIndex]?.label ?? ""
            : null;

  function go(next: CreateStage): void { setHistory((items) => [...items, stage]); setStage(next); setError(""); setSelected(0); setEditAction("none"); setEditBuffer(""); }
  function back(): void { const previous = history.at(-1); if (!previous) return; setHistory((items) => items.slice(0, -1)); setStage(previous); setError(""); setEditAction("none"); }
  function optionalKey(label: string): string {
    const base = label.trim().toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_+|_+$/g, "") || "field";
    const used = new Set([...presetAttributes, ...attributes].map((item) => item.key)); let key = base; let suffix = 2;
    while (used.has(key)) key = `${base}_${suffix++}`;
    return key;
  }
  function commitListEdit(): void {
    const label = editBuffer.trim(); if (!label) { setError("A name is required."); return; }
    if (editAction === "add") {
      if (stage === "tags") setTags((items) => items.some((item) => item.name.toLocaleLowerCase() === label.toLocaleLowerCase()) ? items : [...items, { name: label }]);
      else setAttributes((items) => [...items, { key: optionalKey(label), label, languageCode: null, required: false, visible: false, displayOrder: items.length }]);
    } else if (editAction === "rename") {
      if (stage === "tags") setTags((items) => items.map((item, index) => index === selected ? { ...item, name: label } : item));
      else if (stage === "preset") setPresetAttributes((items) => items.map((item, index) => index === selected ? { ...item, label } : item));
      else setAttributes((items) => items.map((item, index) => index === selected ? { ...item, label } : item));
    }
    setEditAction("none"); setEditBuffer(""); setError("");
  }
  function configuration(): WorkbookConfigurationInput {
    return { name: name.trim(), vocabularyKind: selectedType.kind, vocabularyLabel: vocabularyLabel.trim(), vocabularyLanguageCode: selectedType.code,
      presetAttributes, meaningAttributes: meanings.slice(0, meaningCount),
      optionalAttributes: attributes, tagTypes: existingWorkbook ? existingTagTypes : addPosType ? [{ name: "Part of Speech", visible: false, tags }] : [] };
  }
  function submit(config: WorkbookConfigurationInput, confirmed: boolean): void {
    try { onSave(config, confirmed); }
    catch (caught) {
      if (caught instanceof WorkbookDataLossError) {
        setPendingConfiguration(config); setDestructiveFields(caught.impact.populatedFields); setConfirmBuffer(""); setStage("destructive-confirm"); setError("");
      } else setError(caught instanceof Error ? caught.message : "Could not save workbook.");
    }
  }
  function advance(): void {
    if (stage === "name") { if (!name.trim()) { setError("Workbook name is required."); return; } go("type"); return; }
    if (stage === "type") {
      const typeChanged = !existingWorkbook || selectedType.kind !== existingWorkbook.vocabularyKind || selectedType.code !== existingWorkbook.vocabularyLanguageCode;
      if (typeChanged) {
        setVocabularyLabel(selectedType.kind === "preset_language" ? selectedType.label : "Vocabulary");
        if (!existingWorkbook) { setAddPosType(selectedType.kind !== "non_language");
          if (presetLanguage !== selectedType.code) { setPresetAttributes(createPresetAttributes(selectedType.code)); setPresetLanguage(selectedType.code); setTags([]); } }
      }
      if (selectedType.kind === "other_language") setAddPosType(true);
      if (selectedType.kind === "non_language") setAddPosType(false);
      go("label"); return;
    }
    if (stage === "label") {
      if (!vocabularyLabel.trim()) { setError("Vocabulary label is required."); return; }
      go(existingWorkbook ? "meaning-count" : selectedType.kind === "preset_language" ? "preset" : "meaning-count"); return;
    }
    if (stage === "preset") {
      go("pos"); return;
    }
    if (stage === "pos") {
      if (!existingWorkbook && addPosType && selectedType.kind === "preset_language") setTags((current) => [...current, ...(presetDefinition?.partOfSpeechTags ?? []).filter((name) => !current.some((tag) => tag.name.toLocaleLowerCase() === name.toLocaleLowerCase())).map((tagName) => ({ name: tagName }))]);
      else if (!existingWorkbook && !addPosType) setTags([]);
      go(addPosType ? "tags" : "meaning-count"); return;
    }
    if (stage === "tags") { go("meaning-count"); return; }
    if (stage === "meaning-count") {
      const next = Array.from({ length: meaningCount }, (_, index) => meanings[index] ?? { position: index + 1, label: `Meaning ${index + 1}`, languageCode: null });
      setMeanings(next); setMeaningIndex(0); setMeaningPalette(null); go("meaning"); return;
    }
    if (stage === "meaning") {
      const label = meanings[meaningIndex]?.label.trim(); if (!label) { setError("Meaning label is required."); return; }
      if (new Set(meanings.map((item) => item.label.trim().toLocaleLowerCase())).size !== meanings.length) { setError("Meaning labels must be unique."); return; }
      if (meaningIndex + 1 < meaningCount) { setMeaningIndex((index) => index + 1); setMeaningPalette(null); setError(""); return; }
      go("attributes"); return;
    }
    if (stage === "attributes") { go("confirm"); return; }
    if (stage === "confirm") {
      submit(configuration(), false);
    }
  }

  useInput((input, key) => {
    if (key.ctrl && input === "c") return onQuit();
    if (key.escape) return onCancel();
    if (stage === "destructive-confirm") {
      if (key.return) {
        if (confirmBuffer.trim().toLowerCase() !== "yes") setError("Type yes to confirm removal of populated fields.");
        else if (pendingConfiguration) submit(pendingConfiguration, true);
      }
      return;
    }
    if ((key.leftArrow || key.rightArrow) && activeTextValue !== null && activeTextValue.length > 0) return;
    if (key.leftArrow) { if (editAction !== "none") { setEditAction("none"); setEditBuffer(""); } else if (stage === "meaning" && meaningIndex > 0) { setMeaningIndex((index) => index - 1); setMeaningPalette(null); } else back(); return; }
    if (key.rightArrow) { if (editAction === "none") advance(); return; }
    if (editAction !== "none") {
      if (key.return) commitListEdit();
      return;
    }
    if (!existingWorkbook && stage === "type" && (key.upArrow || key.downArrow)) { setTypeIndex((value) => key.upArrow ? (value <= 0 ? VOCABULARY_TYPES.length - 1 : value - 1) : (value + 1) % VOCABULARY_TYPES.length); return; }
    if (stage === "preset") {
      if (key.upArrow || key.downArrow) { setSelected((value) => Math.max(0, Math.min(presetAttributes.length - 1, value + (key.upArrow ? -1 : 1)))); return; }
      if (key.tab || input === " ") {
        const activation = key.tab;
        setPresetAttributes((items) => items.map((field, index) => index !== selected ? field : activation ? { ...field, active: !isActiveAttribute(field) } : { ...field, visible: !field.visible })); return;
      }
      if (key.ctrl && input.toLowerCase() === "r" && presetAttributes[selected]) { setEditAction("rename"); setEditBuffer(presetAttributes[selected].label); return; }
      if ((key.ctrl && input.toLowerCase() === "a") || key.delete) { setError("Preset attributes are fixed. Tab toggles activation."); return; }
    }
    if (stage === "pos" && (key.upArrow || key.downArrow || input === " ")) { setAddPosType((value) => !value); return; }
    if (stage === "meaning-count" && (key.upArrow || key.downArrow)) { setMeaningCount((value) => key.upArrow ? Math.min(5, value + 1) : Math.max(1, value - 1)); return; }
    if (stage === "meaning" && (key.upArrow || key.downArrow)) {
      const next = meaningPalette === null ? 0 : key.upArrow ? (meaningPalette <= 0 ? LANGUAGE_PRESETS.length - 1 : meaningPalette - 1) : (meaningPalette + 1) % LANGUAGE_PRESETS.length;
      setMeaningPalette(next); const preset = LANGUAGE_PRESETS[next]; setMeanings((items) => items.map((item, index) => index === meaningIndex ? { ...item, label: `${preset.label} (${preset.code})`, languageCode: preset.code } : item)); return;
    }
    if (stage === "tags" || stage === "attributes") {
      const items = stage === "tags" ? tags : attributes;
      if (key.upArrow) { setSelected((value) => Math.max(0, value - 1)); return; }
      if (key.downArrow) { setSelected((value) => Math.min(Math.max(0, items.length - 1), value + 1)); return; }
      if (key.ctrl && input.toLowerCase() === "a") { setEditAction("add"); setEditBuffer(""); return; }
      if (key.ctrl && input.toLowerCase() === "r" && items.length) { setEditAction("rename"); setEditBuffer(stage === "tags" ? tags[selected].name : attributes[selected].label); return; }
      if (key.delete && items.length) { stage === "tags" ? setTags((values) => values.filter((_, i) => i !== selected)) : setAttributes((values) => values.filter((_, i) => i !== selected)); setSelected((value) => Math.max(0, value - 1)); return; }
    }
    if (key.return) { advance(); return; }
  });

  const question = ["name"].includes(stage) ? 1 : ["type", "label", "preset", "pos", "tags"].includes(stage) ? 2 : ["meaning-count", "meaning"].includes(stage) ? 3 : stage === "attributes" ? 4 : 4;
  const title = stage === "destructive-confirm" ? "Confirm data removal" : stage === "confirm" ? `Confirm ${existingWorkbook ? "changes" : "creation"}` : `Question ${question}/4`;
  const listItems = stage === "tags" ? tags.map((item) => item.name) : attributes.map((item) => item.label);
  const tagSummary = existingWorkbook ? existingTagTypes.map((type) => `${type.name} (${type.tags.length} tags)`).join(", ") || "None" : addPosType ? `Part of Speech (${tags.length} tags)` : "None";
  const summary = [`Name: ${name}`, `Vocabulary: ${vocabularyLabel} - ${selectedType.label}`, `Active preset attributes: ${presetAttributes.filter(isActiveAttribute).map((item) => item.label).join(", ") || "None"}`, `Tag types: ${tagSummary}`, `Meanings: ${meanings.map((item) => item.label).join(", ")}`, `Optional attributes: ${attributes.map((item) => item.label).join(", ") || "None"}`];
  const description = stageDescription(stage, Boolean(existingWorkbook));
  const blank = compact ? null : <Text>{padLine("", width)}</Text>;
  const listLength = stage === "preset" ? presetAttributes.length : listItems.length;
  const listViewport = Math.max(1, contentRows - 1); // The last row holds the text input or the scroll indicator.
  const firstItem = firstVisibleIndex(listLength, selected, listViewport);
  const listIndicator = <Text color={AUXILIARY_TEXT_COLOR}>{padLine(moreIndicator(firstItem, listViewport, listLength), width)}</Text>;
  return <Box flexDirection="column"><PageTitle text={title} width={width} /><Text color={AUXILIARY_TEXT_COLOR}>{padLine(description, width)}</Text>{blank}
    {stage === "name" ? <CaretInputLine key="workbook-name" prefix="Workbook name: " value={name} onChange={(value) => { setName(value); setError(""); }} width={width} inputKey="workbook-name" /> : null}
    {stage === "type" ? existingWorkbook ? <Text color={SELECTED_TEXT_COLOR}>{padLine(selectedType.label, width)}</Text> : VOCABULARY_TYPES.map((item, index) => <Text key={item.label} color={index === typeIndex ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR}>{padLine(`${index === typeIndex ? ">" : " "} ${item.label}`, width)}</Text>) : null}
    {stage === "label" ? <CaretInputLine key="vocabulary-label" prefix="Vocabulary label: " value={vocabularyLabel} onChange={(value) => { setVocabularyLabel(value); setError(""); }} width={width} inputKey="vocabulary-label" /> : null}
    {stage === "preset" ? <>{presetAttributes.slice(firstItem, firstItem + listViewport).map((field, index) => <Text key={field.key} color={firstItem + index === selected ? SELECTED_TEXT_COLOR : "white"}><AttributeRowText text={padLine(`${firstItem + index === selected ? ">" : " "} ${field.label} [${field.visible ? "shown" : "hidden"}]`, width)} inactiveLabel={isActiveAttribute(field) ? undefined : field.label} /></Text>)}{editAction === "rename" ? <CaretInputLine prefix="Rename: " value={editBuffer} onChange={setEditBuffer} width={width} inputKey={`preset-rename-${selected}`} /> : listLength > listViewport ? listIndicator : null}</> : null}
    {stage === "pos" ? <><Text color={addPosType ? SUCCESS_COLOR : AUXILIARY_TEXT_COLOR}>{padLine(`Add Part of Speech: ${addPosType ? "Yes" : "No"}`, width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{padLine((presetDefinition?.partOfSpeechTags ?? []).length ? `Preset tags: ${(presetDefinition?.partOfSpeechTags ?? []).join(", ")}` : "No preset tags are currently defined for this language.", width)}</Text></> : null}
    {stage === "meaning-count" ? <Text>{padLine(`Meaning attributes: ${meaningCount}`, width)}</Text> : null}
    {stage === "meaning" ? <><CaretInputLine key={`meaning-${meaningIndex}`} prefix={`Meaning ${meaningIndex + 1}/${meaningCount}: `} value={meanings[meaningIndex]?.label ?? ""} onChange={(value) => { setMeaningPalette(null); setMeanings((items) => items.map((item, index) => index === meaningIndex ? { ...item, label: value, languageCode: null } : item)); setError(""); }} width={width} inputKey={`meaning-${meaningIndex}`} />{meaningPalette !== null ? LANGUAGE_PRESETS.map((item, index) => <Text key={item.code} color={index === meaningPalette ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR}>{padLine(`${index === meaningPalette ? ">" : " "} ${item.label} (${item.code})`, width)}</Text>) : null}</> : null}
    {(stage === "tags" || stage === "attributes") ? <>{listItems.length ? listItems.slice(firstItem, firstItem + listViewport).map((item, index) => <Text key={`${firstItem + index}-${item}`} color={firstItem + index === selected ? SELECTED_TEXT_COLOR : "white"}>{padLine(`${firstItem + index === selected ? ">" : " "} ${item}`, width)}</Text>) : <Text color={AUXILIARY_TEXT_COLOR}>{padLine(stage === "tags" ? "No tags." : "No optional attributes.", width)}</Text>}{editAction !== "none" ? <CaretInputLine key={`${stage}-${editAction}-${selected}`} prefix={`${editAction === "add" ? "Add" : "Rename"}: `} value={editBuffer} onChange={(value) => { setEditBuffer(value); setError(""); }} width={width} inputKey={`${stage}-${editAction}-${selected}`} /> : listIndicator}</> : null}
    {stage === "confirm" ? <>{summary.map((line) => <Text key={line}>{padLine(line, width)}</Text>)}</> : null}
    {stage === "destructive-confirm" ? <><ScrollRows rows={destructiveFields.map((field) => ({ id: field.label, element: <Text color={ERROR_COLOR}>{padLine(`${field.label}: ${field.valueCount} populated value(s)`, width)}</Text> }))} maxRows={contentRows - (compact ? 1 : 2)} width={width} />{blank}<CaretInputLine key="workbook-destructive-confirm" prefix="Confirmation: " value={confirmBuffer} onChange={(value) => { setConfirmBuffer(value); setError(""); }} width={width} color={HIGHLIGHT_COLOR} inputKey="workbook-destructive-confirm" /></> : null}
    {blank}<Text color={ERROR_COLOR}>{padLine(error, width)}</Text>{blank}<HintBar hints={stageHints(stage, { existing: Boolean(existingWorkbook), editingItem: editAction !== "none", typing: Boolean(activeTextValue) })} width={width} /></Box>;
}
