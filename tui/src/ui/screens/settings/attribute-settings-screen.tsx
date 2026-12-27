import { useEffect, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { isActiveAttribute } from "../../../domain/attributes.js";
import { MetadataAttribute } from "../../../data/db.js";
import { type SettingsPanelControls, type AttributeDraftControls } from "./settings-screen.js";
import { CaretInputLine } from "../../components/text-input.js";
import { SELECTED_TEXT_COLOR, AUXILIARY_TEXT_COLOR } from "../../theme.js";
import { padLine } from "../../text-layout.js";
import { AttributeRowText } from "../../components/attribute-row-text.js";

type AttributeSection = "vocabulary" | "meaning" | "preset" | "optional";
type AttributeSelection = { section: AttributeSection; fieldIndex: number | null };

export function MetadataSettingsScreen({ onCancel, panel, draft }: { panel: SettingsPanelControls; draft: AttributeDraftControls; onCancel: () => void }): JSX.Element {
  const { stdout } = useStdout();
  const [width, setWidth] = useState(() => stdout?.columns ?? 80);
  const [height, setHeight] = useState(() => stdout?.rows ?? 24);
  const { vocabularyLabel, setVocabularyLabel, fields, setFields } = draft;
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [editAction, setEditAction] = useState<"none" | "add" | "rename">("none");
  const [buffer, setBuffer] = useState("");
  const [message, setMessage] = useState("");
  const meanings = fields.filter((field) => field.role === "meaning");
  const presets = fields.filter((field) => Boolean(field.presetKey));
  const optional = fields.filter((field) => field.role === "optional" && !field.presetKey);
  const selections: AttributeSelection[] = [
    { section: "vocabulary", fieldIndex: null },
    ...fields.map((field, fieldIndex) => ({ section: field.presetKey ? "preset" as const : field.role as "meaning" | "optional", fieldIndex })),
    ...(optional.length === 0 ? [{ section: "optional" as const, fieldIndex: null }] : []),
  ];
  const safeSelectedIndex = Math.min(selectedIndex, Math.max(0, selections.length - 1));
  const selected = selections[safeSelectedIndex];
  const selectedField = selected?.fieldIndex == null ? null : fields[selected.fieldIndex];

  useEffect(() => { if (!stdout) return; const f = () => { setWidth(stdout.columns ?? 80); setHeight(stdout.rows ?? 24); }; stdout.on("resize", f); return () => { stdout.off("resize", f); }; }, [stdout]);
  useEffect(() => { if (selectedIndex !== safeSelectedIndex) setSelectedIndex(safeSelectedIndex); }, [selectedIndex, safeSelectedIndex]);

  function nextKey(section: "meaning" | "optional", label: string): string {
    const used = new Set(fields.map((field) => field.key));
    if (section === "meaning") {
      let suffix = 1; let key = `meaning_${suffix}`;
      while (used.has(key)) key = `meaning_${++suffix}`;
      return key;
    }
    const raw = label.trim().toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_+|_+$/g, "") || "field";
    let key = raw; let suffix = 1;
    while (used.has(key) || key === "vocab") key = `${raw}_${++suffix}`;
    return key;
  }
  function labelsAreUnique(section: AttributeSection, label: string, ignoredField?: MetadataAttribute): boolean {
    return !fields.some((field) => field !== ignoredField && (section === "meaning" ? field.role === "meaning" : field.role === "optional") && field.label.trim().toLocaleLowerCase() === label.trim().toLocaleLowerCase());
  }
  function togglePreset(): void {
    if (selected.section !== "preset" || !selectedField) return;
    setFields((current) => current.map((field) => field === selectedField ? { ...field, active: !isActiveAttribute(field) } : field));
    setMessage("");
  }
  function beginAdd(): void {
    if (selected.section === "preset") { setMessage("Preset attributes are fixed. T toggles activation."); return; }
    if (selected.section === "vocabulary") { setMessage("Vocabulary cannot be added or removed."); return; }
    if (selected.section === "meaning" && meanings.length >= 5) { setMessage("A workbook can have at most five meaning attributes."); return; }
    setEditAction("add"); setBuffer(""); setMessage(`Enter a new ${selected.section === "meaning" ? "meaning" : "optional"} attribute name.`);
  }
  function beginRename(): void {
    setEditAction("rename"); setBuffer(selected.section === "vocabulary" ? vocabularyLabel : selectedField?.label ?? ""); setMessage("Enter a new display name.");
  }
  function promoteSelectedMeaning(): void {
    if (selected.section !== "meaning" || !selectedField || meanings[0] === selectedField) return;
    if (selectedField.id === undefined) { setMessage("Save this new meaning before making it the Primary Meaning."); return; }
    try {
      setFields((current) => {
        const promoted = current.find((field) => field.id === selectedField.id)!;
        const reorderedMeanings = [
          { ...promoted, required: false },
          ...current.filter((field) => field.role === "meaning" && field.id !== promoted.id).map((field) => ({ ...field, required: false })),
        ];
        return [...reorderedMeanings, ...current.filter((field) => field.role === "optional")];
      });
      setSelectedIndex(1);
      setMessage(`${selectedField.label} will become the Primary Meaning when changes are saved.`);
    } catch (caught) { setMessage(caught instanceof Error ? caught.message : "Could not check this meaning."); }
  }
  function commitEdit(): void {
    const label = buffer.trim();
    if (!label) { setMessage("Attribute name is required."); return; }
    if (editAction === "rename") {
      if (selected.section === "vocabulary") setVocabularyLabel(label);
      else if (selectedField) {
        if (!labelsAreUnique(selected.section, label, selectedField)) { setMessage("Attribute names must be unique within this section."); return; }
        setFields((current) => current.map((field) => field === selectedField ? { ...field, label } : field));
      }
    } else {
      const section = selected.section as "meaning" | "optional";
      if (!labelsAreUnique(section, label)) { setMessage("Attribute names must be unique within this section."); return; }
      const newField: MetadataAttribute = { key: nextKey(section, label), role: section, label, languageCode: null, required: false, visible: false, displayOrder: section === "meaning" ? meanings.length + 1 : optional.length + 1 };
      setFields((current) => section === "meaning" ? [...current.filter((field) => field.role === "meaning"), newField, ...current.filter((field) => field.role === "optional")] : [...current, newField]);
      setSelectedIndex(section === "meaning" ? 1 + meanings.length : 1 + meanings.length + presets.length + optional.length);
    }
    setEditAction("none"); setBuffer(""); setMessage("");
  }
  const focused = panel.focused;
  useInput((input, key) => {
    if (!focused) return;
    if (key.ctrl && input === "c") return;
    if (editAction !== "none") {
      if (key.escape) { setEditAction("none"); setBuffer(""); setMessage(""); return; }
      if (key.return) { commitEdit(); return; }
      return;
    }
    if (key.escape) { onCancel(); return; }
    if (key.upArrow) { if (safeSelectedIndex === 0) panel.onTop(); else setSelectedIndex((value) => Math.max(0, value - 1)); setMessage(""); return; }
    if (key.downArrow) { setSelectedIndex((value) => Math.min(selections.length - 1, value + 1)); setMessage(""); return; }
    if (key.ctrl && input.toLowerCase() === "p") { promoteSelectedMeaning(); return; }
    if (key.ctrl && input.toLowerCase() === "a") { beginAdd(); return; }
    if (key.ctrl && input.toLowerCase() === "r") { beginRename(); return; }
    if (key.tab) { togglePreset(); return; }
    if (input === " ") {
      if (selected.section === "vocabulary") { setMessage("Vocabulary is always shown."); return; }
      if (selectedField) setFields((current) => current.map((field) => field === selectedField ? { ...field, visible: !field.visible } : field));
      return;
    }
    if (key.delete) {
      if (selected.section === "preset") { setMessage("Preset attributes cannot be removed. Tab toggles activation."); return; }
      if (selected.section === "vocabulary") { setMessage("Vocabulary cannot be deleted."); return; }
      if (!selectedField) return;
      if (selected.section === "meaning" && meanings[0] === selectedField) { setMessage("The Primary Meaning cannot be deleted."); return; }
      setFields((current) => current.filter((field) => field !== selectedField)); setSelectedIndex((value) => Math.max(0, value - 1)); setMessage(`${selectedField.label} will be removed if changes are saved.`);
    }
  });

  const meaningFooter = meanings[0] === selectedField ? "↑↓ navigate | Ctrl+A add | Ctrl+R rename | Space show/hide | Esc leave" : `↑↓ navigate | Ctrl+A add | Ctrl+R rename${selectedField?.id === undefined ? "" : " | Ctrl+P make primary"} | Space show/hide | Del remove | Esc leave`;
  const footer = editAction !== "none" ? "Enter confirm | Esc cancel edit" : selected.section === "vocabulary" ? "↑↓ navigate | Ctrl+R rename | Esc leave" : selected.section === "meaning" ? meaningFooter : selected.section === "preset" ? "↑↓ select | Tab active/inactive | Ctrl+R rename | Space show/hide | Esc leave" : "↑↓ navigate | Ctrl+A add | Ctrl+R rename | Space show/hide | Del remove | Esc leave";
  useEffect(() => {
    panel.setNavigationHint(footer);
    return () => panel.setNavigationHint("");
  }, [panel.setNavigationHint, footer]);
  const lines: Array<{ text: string; color?: string; borderColor?: string; bold?: boolean; selected?: boolean; inactiveLabel?: string }> = [];
  function group(section: AttributeSection, title: string, description: string, members: Array<{ field: MetadataAttribute; index: number }>): void {
    const borderColor = focused && selected.section === section ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR;
    const innerWidth = Math.max(1, width - 4);
    const line = (text: string, color?: string, bold?: boolean, focused = false, inactiveLabel?: string) => lines.push({ text: padLine(text, innerWidth), color, borderColor, bold, selected: focused, inactiveLabel });
    lines.push({ text: `┌${"─".repeat(Math.max(1, width - 2))}┐`, color: borderColor });
    line(title, borderColor, true);
    line(description, AUXILIARY_TEXT_COLOR);
    if (section === "vocabulary") line(`${focused && selected.section === "vocabulary" ? ">" : " "} ${vocabularyLabel} [shown] (required)`, focused && selected.section === "vocabulary" ? SELECTED_TEXT_COLOR : "white", false, focused && selected.section === "vocabulary");
    else if (!members.length) line(`${focused && selected.section === section ? ">" : " "} No optional attributes`, AUXILIARY_TEXT_COLOR, false, focused && selected.section === section);
    else for (const { field, index } of members) {
      const rowFocused = focused && selected.fieldIndex === index;
      const color = rowFocused ? SELECTED_TEXT_COLOR : "white";
      line(`${rowFocused ? ">" : " "} ${field.label} [${field.visible ? "shown" : "hidden"}]${meanings[0] === field ? " (primary)" : ""}`, color, false, rowFocused, isActiveAttribute(field) ? undefined : field.label);
    }
    lines.push({ text: `└${"─".repeat(Math.max(1, width - 2))}┘`, color: borderColor });
  }
  const indexed = fields.map((field, index) => ({ field, index }));
  group("vocabulary", "Vocabulary", "The workbook type is fixed. This display name can be changed.", []);
  group("meaning", "Meanings", "Meaning values are optional. Space shows or hides a column. Up to five meanings.", indexed.filter(({ field }) => field.role === "meaning"));
  if (presets.length) group("preset", "Language Preset Attributes", "Rename, activate, or change visibility. Preset membership is fixed.", indexed.filter(({ field }) => Boolean(field.presetKey)));
  group("optional", "Optional Attributes", "Custom fields can be added, renamed, shown, hidden, or removed.", indexed.filter(({ field }) => field.role === "optional" && !field.presetKey));
  // Leave one terminal row free so Ink keeps its incremental-render cache current.
  const viewportSize = Math.max(1, height - 10 - (editAction !== "none" ? 1 : 0) - (!focused ? 1 : 0));
  const focusedLine = focused ? Math.max(0, lines.findIndex((line) => line.selected)) : 0;
  const firstLine = Math.max(0, Math.min(lines.length - viewportSize, focusedLine - Math.floor(viewportSize / 2)));
  return <Box flexDirection="column"><Text color={AUXILIARY_TEXT_COLOR}>{padLine("Configure field names, activation, and visibility. Changes are staged.", width)}</Text><Text color={message ? "red" : AUXILIARY_TEXT_COLOR}>{padLine(message, width)}</Text>
    {lines.slice(firstLine, firstLine + viewportSize).map((line, index) => <Text key={firstLine + index} color={line.borderColor ?? line.color}>{line.borderColor ? <>{"│ "}<Text color={line.color} bold={line.bold}><AttributeRowText text={line.text} inactiveLabel={line.inactiveLabel} /></Text>{" │"}</> : line.text}</Text>)}
    {editAction !== "none" ? <CaretInputLine key={`${editAction}-${selectedIndex}`} prefix={`${editAction === "add" ? "New attribute" : "Display name"}: `} value={buffer} onChange={(value) => { setBuffer(value); setMessage(""); }} width={width} focus={focused} color="cyan" inputKey={`${editAction}-${selectedIndex}`} /> : null}
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine(`${firstLine > 0 ? "↑ more above" : ""}${firstLine + viewportSize < lines.length ? "  ↓ more below" : ""}`, width)}</Text></Box>;
}
