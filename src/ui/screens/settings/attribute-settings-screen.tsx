import { useEffect, useState } from "react";
import { useInput } from "ink";
import { isActiveAttribute } from "../../../domain/attributes.js";
import type { MetadataAttribute, WorkbookAttributesDraft } from "../../../data/db.js";
import type { KeyHint } from "../../components/hint-bar.js";
import { rowMarker, SETTING_TABLE_WIDTH, SettingEditRow, SettingList, SettingRow, type SettingLine } from "../../components/setting-rows.js";
import { displayWidth, padLine } from "../../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, SHOWN_TEXT_COLOR } from "../../theme.js";
import { DELETE_HINTS, handleDeleteKey, handleEditKey, handlePanelKey, panelHints, wordCount, type PanelMessage, type SettingsPanel } from "./settings-panel.js";

type AttributeSection = "vocabulary" | "meaning" | "preset" | "optional";
/** Without a field, a selection is the vocabulary row or a section's add row. */
type AttributeSelection = { section: AttributeSection; field?: MetadataAttribute };
type Edit = { kind: "add" | "rename"; value: string };

const MAX_MEANINGS = 5;
const STATUS_WIDTH = "inactive".length;

function sectionOf(field: MetadataAttribute): AttributeSection {
  return field.presetKey ? "preset" : field.role as "meaning" | "optional";
}

const PART_SECTIONS: Record<"meanings" | "fields", readonly AttributeSection[]> = { meanings: ["meaning"], fields: ["vocabulary", "preset", "optional"] };
const NUMBER_WIDTH = 3;

export function AttributeSettings({ panel, part, draft, wordsWithField, onChange }: { panel: SettingsPanel; /** Shows only these fields, as one plain list. */ part?: "meanings" | "fields"; draft: WorkbookAttributesDraft; wordsWithField: (field: MetadataAttribute) => number; onChange: (draft: WorkbookAttributesDraft) => void }): JSX.Element {
  const { vocabularyLabel, fields } = draft;
  const { width, focused } = panel;
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [edit, setEdit] = useState<Edit>();
  /** Number of words that lose text, while a delete waits for an answer. */
  const [deleting, setDeleting] = useState<number>();
  const [message, setMessage] = useState<PanelMessage>();
  const meanings = fields.filter((field) => sectionOf(field) === "meaning");
  const presets = fields.filter((field) => sectionOf(field) === "preset");
  const optional = fields.filter((field) => sectionOf(field) === "optional");
  const canAddMeaning = meanings.length < MAX_MEANINGS;
  const allSelections: AttributeSelection[] = [
    { section: "vocabulary" },
    ...meanings.map((field) => ({ section: "meaning" as const, field })),
    ...(canAddMeaning ? [{ section: "meaning" as const }] : []),
    ...presets.map((field) => ({ section: "preset" as const, field })),
    ...optional.map((field) => ({ section: "optional" as const, field })),
    { section: "optional" },
  ];
  const selections = part ? allSelections.filter(({ section }) => PART_SECTIONS[part].includes(section)) : allSelections;
  const safeSelectedIndex = Math.min(selectedIndex, selections.length - 1);
  const { section, field: selectedField } = selections[safeSelectedIndex];
  const isPrimary = selectedField !== undefined && selectedField === meanings[0];
  /** Added to a saved workbook, and not saved yet. */
  const isNew = (field: MetadataAttribute): boolean => !panel.step && field.id === undefined;

  useEffect(() => { if (selectedIndex !== safeSelectedIndex) setSelectedIndex(safeSelectedIndex); }, [selectedIndex, safeSelectedIndex]);

  function setFields(next: MetadataAttribute[]): void { onChange({ ...draft, fields: next }); }
  function changeSelected(change: Partial<MetadataAttribute>): void {
    setFields(fields.map((field) => field === selectedField ? { ...field, ...change } : field));
  }
  function nextKey(role: "meaning" | "optional", label: string): string {
    const used = new Set(fields.map((field) => field.key));
    if (role === "meaning") {
      let suffix = 1; let key = `meaning_${suffix}`;
      while (used.has(key)) key = `meaning_${++suffix}`;
      return key;
    }
    const raw = label.trim().toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_+|_+$/g, "") || "field";
    let key = raw; let suffix = 1;
    while (used.has(key) || key === "vocab") key = `${raw}_${++suffix}`;
    return key;
  }
  function labelIsUnique(label: string, ignored?: MetadataAttribute): boolean {
    return !fields.some((field) => field !== ignored && (section === "meaning" ? field.role === "meaning" : field.role === "optional")
      && field.label.trim().toLocaleLowerCase() === label.toLocaleLowerCase());
  }
  function beginAdd(): void {
    const target = part === "fields" ? "optional" : section; // The only kind of field that this page can add.
    if (target === "preset") setMessage({ text: "Language preset attributes are fixed. I activates or deactivates one." });
    else if (target === "vocabulary") setMessage({ text: "Select a meaning or an optional attribute first, then press A." });
    else if (target === "meaning" && !canAddMeaning) setMessage({ text: `A workbook can have at most ${MAX_MEANINGS} meanings.`, error: true });
    else {
      setSelectedIndex(selections.findIndex((selection) => selection.section === target && !selection.field));
      setEdit({ kind: "add", value: "" }); setMessage(undefined);
    }
  }
  function beginRename(): void {
    if (section !== "vocabulary" && !selectedField) { beginAdd(); return; }
    setEdit({ kind: "rename", value: selectedField?.label ?? vocabularyLabel }); setMessage(undefined);
  }
  function commitEdit(): void {
    if (!edit) return;
    const label = edit.value.trim();
    if (!label) { setMessage({ text: "Attribute name is required.", error: true }); return; }
    if (edit.kind === "rename" && section === "vocabulary") onChange({ ...draft, vocabularyLabel: label });
    else {
      if (!labelIsUnique(label, edit.kind === "rename" ? selectedField : undefined)) {
        setMessage({ text: "Attribute names must be unique within this section.", error: true }); return;
      }
      if (edit.kind === "rename") changeSelected({ label });
      else {
        const role = section as "meaning" | "optional";
        const added: MetadataAttribute = {
          key: nextKey(role, label), role, label, languageCode: null, required: false, visible: false,
          displayOrder: (role === "meaning" ? meanings : optional).length + 1,
        };
        setFields(role === "meaning" ? [...meanings, added, ...presets, ...optional] : [...meanings, ...presets, ...optional, added]);
      }
    }
    setEdit(undefined); setMessage(undefined);
  }
  function toggleVisible(): void {
    if (section === "vocabulary") setMessage({ text: "The vocabulary column is always shown." });
    else if (selectedField && !isActiveAttribute(selectedField)) setMessage({ text: "Press I to activate this attribute before showing it in the list." });
    else if (selectedField) { changeSelected({ visible: !selectedField.visible }); setMessage(undefined); }
  }
  function toggleActive(): void {
    if (section !== "preset" || !selectedField) return;
    changeSelected({ active: !isActiveAttribute(selectedField) }); setMessage(undefined);
  }
  function makePrimary(): void {
    if (section !== "meaning" || !selectedField || isPrimary) return;
    if (isNew(selectedField)) { setMessage({ text: "Save this new meaning before making it the Primary Meaning." }); return; }
    setFields([selectedField, ...meanings.filter((field) => field !== selectedField)].map((field) => ({ ...field, required: false })).concat(presets, optional));
    setSelectedIndex(selections.findIndex((selection) => selection.section === "meaning"));
    setMessage({ text: panel.step ? `${selectedField.label} is the primary meaning now.` : `${selectedField.label} will become the Primary Meaning when you save.` });
  }
  function beginDelete(): void {
    if (section === "preset") setMessage({ text: "Language preset attributes cannot be deleted. I deactivates one." });
    else if (section === "vocabulary") setMessage({ text: "The vocabulary cannot be deleted." });
    else if (isPrimary) setMessage({ text: "The Primary Meaning cannot be deleted." });
    else if (selectedField) { setDeleting(wordsWithField(selectedField)); setMessage(undefined); }
  }
  function confirmDelete(): void {
    setDeleting(undefined);
    if (!selectedField) return;
    setFields(fields.filter((field) => field !== selectedField));
    setSelectedIndex(safeSelectedIndex - 1);
    setMessage({ text: selectedField.id === undefined ? `${selectedField.label} deleted.` : `${selectedField.label} will be deleted when you save.` });
  }

  useInput((input, key) => {
    if (!focused) return;
    if (edit) {
      handleEditKey(input, key, {
        commit: commitEdit,
        cancel: () => { setEdit(undefined); setMessage(undefined); },
        clear: () => { setEdit({ ...edit, value: "" }); setMessage(undefined); },
        say: setMessage,
      });
      return;
    }
    if (deleting !== undefined) { handleDeleteKey(input, key, { confirm: confirmDelete, cancel: () => setDeleting(undefined) }); return; }
    if (handlePanelKey(panel, input, key)) { setMessage(undefined); return; }
    panel.setNotice();
    if (key.upArrow) { setMessage(undefined); if (safeSelectedIndex === 0) panel.onTop(); else setSelectedIndex(safeSelectedIndex - 1); }
    else if (key.downArrow) { setMessage(undefined); setSelectedIndex(Math.min(selections.length - 1, safeSelectedIndex + 1)); }
    else if (key.return) beginRename();
    else if (key.delete) beginDelete();
    else if (input === " " || key.leftArrow || key.rightArrow) toggleVisible();
    else if (key.ctrl || key.meta) return;
    else if (input.toLowerCase() === "a") beginAdd();
    else if (input.toLowerCase() === "d") beginDelete();
    else if (input.toLowerCase() === "i") toggleActive();
    else if (input.toLowerCase() === "p") makePrimary();
  });

  const roomy = width >= SETTING_TABLE_WIDTH;
  const gap = roomy ? "   " : "  ";
  const columnHeading = roomy ? "List column" : "List";
  const visibilityWidth = Math.max(displayWidth(columnHeading), displayWidth("○ hidden"));
  const numberWidth = part === "meanings" ? NUMBER_WIDTH : 0;
  const nameSpace = width - 4 - visibilityWidth - STATUS_WIDTH - gap.length * 2;
  const nameWidth = Math.max(4, Math.min(nameSpace, Math.max(23, ...[vocabularyLabel, ...fields.map(({ label }) => label)].map((label) => displayWidth(label)))));
  const tableWidth = Math.min(width, Math.max(SETTING_TABLE_WIDTH, 4 + nameWidth + visibilityWidth + STATUS_WIDTH + gap.length * 2));

  const lines: SettingLine[] = [];
  const numbered = (index: number): string => numberWidth ? String(index + 1).padEnd(numberWidth) : "";
  function pushRow(id: string, selection: AttributeSelection): void {
    const { field } = selection;
    const focusedRow = focused && section === selection.section && selectedField === field;
    const adding = !field && selection.section !== "vocabulary";
    if (adding && !(focusedRow && edit)) {
      lines.push({ id, focused: focusedRow, element: <SettingRow focused={focusedRow} width={tableWidth} cells={[
        { text: rowMarker(focusedRow) + (selection.section === "meaning" ? "+ Add meaning" : "+ Add optional attribute"), color: ACCENT_COLOR },
      ]} /> });
      return;
    }
    const inactive = field !== undefined && !isActiveAttribute(field);
    const visible = field ? field.visible : !adding;
    const visibility = padLine(inactive ? "-" : visible ? "● shown" : "○ hidden", visibilityWidth);
    const status = adding || (field && isNew(field)) ? "new" : !field ? (part ? "the word" : "required") : field === meanings[0] ? "primary" : inactive ? "inactive" : "";
    if (focusedRow && edit) {
      lines.push({ id: "edit", focused: true, element: <SettingEditRow before={numbered(field ? meanings.indexOf(field) : meanings.length)} value={edit.value} inputWidth={nameWidth - numberWidth} after={gap + visibility + gap + status} width={tableWidth} inputKey="attribute-edit"
        onChange={(value) => { setEdit((current) => current && { ...current, value }); setMessage(undefined); }} /> });
      return;
    }
    lines.push({ id, focused: focusedRow, element: <SettingRow focused={focusedRow} danger={deleting !== undefined} width={tableWidth} cells={[
      { text: rowMarker(focusedRow) + (field ? numbered(meanings.indexOf(field)) : "") + padLine(field?.label ?? vocabularyLabel, nameWidth - numberWidth, "middle") + gap, color: inactive ? AUXILIARY_TEXT_COLOR : undefined },
      { text: visibility, color: visible && !inactive ? SHOWN_TEXT_COLOR : AUXILIARY_TEXT_COLOR },
      { text: gap + status, color: AUXILIARY_TEXT_COLOR },
    ]} /> });
  }
  function group(name: AttributeSection, heading: string): void {
    if (lines.length && !part) lines.push({ id: `space-${name}`, spacer: true });
    if (!part) lines.push({ id: `heading-${name}`, element: <SettingRow width={tableWidth} cells={[{ text: `  ${heading}`, color: AUXILIARY_TEXT_COLOR }]} /> });
    for (const selection of selections) if (selection.section === name) pushRow(selection.field ? `field-${selection.field.key}` : `row-${name}`, selection);
  }
  const addingMeaning = edit?.kind === "add" && section === "meaning";
  group("vocabulary", "Vocabulary");
  group("meaning", `Meanings  ${meanings.length + (addingMeaning ? 1 : 0)} of ${MAX_MEANINGS}`);
  if (presets.length) group("preset", "Language preset");
  group("optional", "Optional");

  function describe(): string {
    if (edit?.kind === "add") return `New ${section === "meaning" ? "meaning" : "optional attribute"}: type a name, then press Enter.`;
    if (edit) return `${selectedField?.label ?? vocabularyLabel}: type a new name, then press Enter.`;
    if (section === "vocabulary") return `${vocabularyLabel}: the word you are learning, always shown in the list.`;
    if (!selectedField) return section === "meaning" ? "Add another meaning, such as a second language." : "Add your own field, such as a note or a source.";
    const { label, id } = selectedField;
    if (deleting !== undefined) {
      if (panel.step) return `Delete ${label}?`;
      if (id === undefined) return `Delete ${label}? It has not been saved yet.`;
      return deleting ? `Delete ${label}? Its text will be removed from ${wordCount(deleting)} when you save.` : `Delete ${label}? No words have text for it.`;
    }
    if (isPrimary) return `${label}: primary meaning, shown first in practice.`;
    if (section === "meaning") return isNew(selectedField) ? `${label}: new meaning, added when you save.` : `${label}: another meaning. P makes it the primary meaning.`;
    if (section === "optional") return isNew(selectedField) ? `${label}: new attribute, added when you save.` : `${label}: your own field.`;
    if (isActiveAttribute(selectedField)) return `${label}: comes with the workbook's language.`;
    const inactive = `${label}: inactive. Its text is kept, and comes back when you activate it.`;
    return displayWidth(inactive) <= width - 2 ? inactive : `${label}: inactive. Its text is kept for when you activate it.`;
  }
  const hints: KeyHint[] = [["↑↓ choose", "↑↓"]];
  if (selectedField && !isActiveAttribute(selectedField)) hints.push("I activate");
  else if (!selectedField && section !== "vocabulary") hints.push("Enter add");
  else {
    hints.push("Enter rename");
    if (selectedField) hints.push(["Space show/hide", "Space show"]);
    if (section === "optional" || (section === "meaning" && canAddMeaning)) hints.push("A add");
    if (section === "meaning" && !isPrimary && selectedField && !isNew(selectedField)) hints.push(["P make primary", "P primary"]);
    if (section === "optional" || (section === "meaning" && !isPrimary)) hints.push("D delete");
    if (section === "preset") hints.push("I deactivate");
  }

  const note = message?.text ?? (edit || deleting !== undefined ? describe() : "");
  if (panel.step) return panel.step.render({ lines, note, danger: message?.error || deleting !== undefined, hints: deleting !== undefined ? DELETE_HINTS : panelHints(panel, hints, edit !== undefined) });
  return <SettingList header={`    ${padLine("Name", nameWidth)}${gap}${padLine(columnHeading, visibilityWidth)}${gap}Status`} lines={lines}
    detail={message?.text ?? (focused ? describe() : "Fields that every word in this workbook can have.")} danger={message?.error || deleting !== undefined}
    hints={deleting !== undefined ? DELETE_HINTS : panelHints(panel, hints, edit !== undefined)} footerRows={width < 80 ? 2 : 1} width={width} height={panel.height} maxRows={panel.maxRows} />;
}
