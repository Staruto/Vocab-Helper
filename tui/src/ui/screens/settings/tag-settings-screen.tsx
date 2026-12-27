import { useEffect, useMemo, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { TagDataLossError, TagTypeDraft, WorkbookRow, WorkbookTagsDraft } from "../../../data/db.js";
import { type SettingsPanelControls, type TagDraftControls } from "./settings-screen.js";
import { CaretInputLine } from "../../components/text-input.js";
import { backend } from "../../services.js";
import { centerLine, padLine, rightLine } from "../../text-layout.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_TEXT_COLOR } from "../../theme.js";

type TagSelection = { kind: "type"; typeIndex: number } | { kind: "tag"; typeIndex: number; tagIndex: number } | { kind: "add-type" };

function tagDraftSignature(types: TagTypeDraft[]): string {
  return JSON.stringify(types.map((type) => ({ id: type.id, name: type.name, visible: type.visible, tags: type.tags.map((tag) => ({ id: tag.id, name: tag.name })) })));
}

export function TagSettingsScreen({ workbook, onSave, onCancel, onQuit, panel, draft }: { panel?: SettingsPanelControls; draft?: TagDraftControls; workbook: WorkbookRow; onSave: (draft: WorkbookTagsDraft, confirmDataLoss: boolean) => void; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { stdout } = useStdout();
  const [width, setWidth] = useState(() => stdout?.columns ?? 80);
  const [height, setHeight] = useState(() => stdout?.rows ?? 24);
  const initialTypes = useMemo<TagTypeDraft[]>(() => backend.listTagTypes(workbook.id).map((type) => ({ id: type.id, name: type.name, visible: type.visible, tags: type.tags.map((tag) => ({ id: tag.id, name: tag.name })) })), [workbook.id]);
  const [localTypes, setLocalTypes] = useState<TagTypeDraft[]>(initialTypes);
  const { types, setTypes } = draft ?? { types: localTypes, setTypes: setLocalTypes };
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [action, setAction] = useState<"none" | "add-type" | "add-tag" | "rename-type" | "rename-tag">("none");
  const [buffer, setBuffer] = useState("");
  const [screenMode, setScreenMode] = useState<"edit" | "exit-confirm" | "destructive-confirm">("edit");
  const [exitChoice, setExitChoice] = useState(0);
  const [confirmBuffer, setConfirmBuffer] = useState("");
  const [removals, setRemovals] = useState<TagDataLossError["impact"]["removals"]>([]);
  const [message, setMessage] = useState("");
  const selections: TagSelection[] = [...types.flatMap((type, typeIndex): TagSelection[] => [{ kind: "type", typeIndex }, ...type.tags.map((_tag, tagIndex): TagSelection => ({ kind: "tag", typeIndex, tagIndex }))]), { kind: "add-type" }];
  const safeSelectedIndex = Math.min(selectedIndex, selections.length - 1);
  const selected = selections[safeSelectedIndex];
  const selectedType = selected.kind === "add-type" ? undefined : types[selected.typeIndex];
  const selectedTag = selected.kind === "tag" ? selectedType?.tags[selected.tagIndex] : undefined;
  const dirty = tagDraftSignature(types) !== tagDraftSignature(initialTypes);
  useEffect(() => { if (!stdout) return; const f = () => { setWidth(stdout.columns ?? 80); setHeight(stdout.rows ?? 24); }; stdout.on("resize", f); return () => { stdout.off("resize", f); }; }, [stdout]);
  useEffect(() => { if (selectedIndex !== safeSelectedIndex) setSelectedIndex(safeSelectedIndex); }, [selectedIndex, safeSelectedIndex]);

  function begin(next: typeof action): void {
    setAction(next); setBuffer(next === "rename-type" ? selectedType?.name ?? "" : next === "rename-tag" ? selectedTag?.name ?? "" : ""); setMessage("");
  }
  function commitEdit(): void {
    const name = buffer.trim();
    if (!name) { setMessage(action.includes("type") ? "Tag type name is required." : "Tag name is required."); return; }
    if (action === "add-type") {
      if (types.some((type) => type.name.toLocaleLowerCase() === name.toLocaleLowerCase())) { setMessage("Tag type names must be unique."); return; }
      setTypes((current) => [...current, { name, visible: false, tags: [] }]);
    } else if (action === "add-tag" && selectedType) {
      if (selectedType.tags.some((tag) => tag.name.toLocaleLowerCase() === name.toLocaleLowerCase())) { setMessage(`Tag names in ${selectedType.name} must be unique.`); return; }
      setTypes((current) => current.map((type) => type === selectedType ? { ...type, tags: [...type.tags, { name }] } : type));
    } else if (action === "rename-type" && selectedType) {
      if (types.some((type) => type !== selectedType && type.name.toLocaleLowerCase() === name.toLocaleLowerCase())) { setMessage("Tag type names must be unique."); return; }
      setTypes((current) => current.map((type) => type === selectedType ? { ...type, name } : type));
    } else if (action === "rename-tag" && selectedType && selectedTag) {
      if (selectedType.tags.some((tag) => tag !== selectedTag && tag.name.toLocaleLowerCase() === name.toLocaleLowerCase())) { setMessage(`Tag names in ${selectedType.name} must be unique.`); return; }
      setTypes((current) => current.map((type) => type === selectedType ? { ...type, tags: type.tags.map((tag) => tag === selectedTag ? { ...tag, name } : tag) } : type));
    }
    setAction("none"); setBuffer(""); setMessage("");
  }
  function save(confirmDataLoss = false): void {
    try { onSave({ types }, confirmDataLoss); }
    catch (caught) {
      if (caught instanceof TagDataLossError) { setRemovals(caught.impact.removals); setConfirmBuffer(""); setScreenMode("destructive-confirm"); setMessage(""); }
      else { setScreenMode("edit"); setMessage(caught instanceof Error ? caught.message : "Could not save tags."); }
    }
  }

  const focused = panel?.focused ?? true;
  useInput((input, key) => {
    if (!focused) return;
    if (key.ctrl && input === "c") return onQuit();
    if (screenMode === "destructive-confirm") {
      if (key.escape) { setScreenMode("edit"); setConfirmBuffer(""); return; }
      if (key.return) { if (confirmBuffer.trim().toLowerCase() === "yes") save(true); else setMessage("Type yes to permanently remove assigned tag data."); return; }
      return;
    }
    if (screenMode === "exit-confirm") {
      if (key.escape) { setScreenMode("edit"); return; }
      if (key.upArrow) { setExitChoice((value) => value <= 0 ? 2 : value - 1); return; }
      if (key.downArrow) { setExitChoice((value) => (value + 1) % 3); return; }
      if (key.return) { if (exitChoice === 0) save(); else if (exitChoice === 1) onCancel(); else setScreenMode("edit"); } return;
    }
    if (action !== "none") {
      if (key.escape) { setAction("none"); setBuffer(""); setMessage(""); return; }
      if (key.return) { commitEdit(); return; }
      return;
    }
    if (key.escape) { if (panel) { onCancel(); return; } if (dirty) { setExitChoice(0); setScreenMode("exit-confirm"); } else onCancel(); return; }
    if (key.upArrow) { if (safeSelectedIndex === 0 && panel) panel.onTop(); else setSelectedIndex((value) => Math.max(0, value - 1)); setMessage(""); return; }
    if (key.downArrow) { setSelectedIndex((value) => Math.min(selections.length - 1, value + 1)); setMessage(""); return; }
    if (key.return && selected.kind === "add-type") { begin("add-type"); return; }
    if (input === " " && selected.kind === "type" && selectedType) {
      setTypes((current) => current.map((type) => type === selectedType ? { ...type, visible: !type.visible } : type));
      setMessage(`${selectedType.name} will be ${selectedType.visible ? "hidden" : "shown"} when changes are saved.`);
      return;
    }
    if (key.ctrl && input.toLowerCase() === "a" && selectedType) { begin("add-tag"); return; }
    if (key.ctrl && input.toLowerCase() === "r") { if (selected.kind === "type") begin("rename-type"); else if (selected.kind === "tag") begin("rename-tag"); return; }
    if (key.delete && selectedType) {
      if (selected.kind === "type") setTypes((current) => current.filter((type) => type !== selectedType));
      else if (selectedTag) setTypes((current) => current.map((type) => type === selectedType ? { ...type, tags: type.tags.filter((tag) => tag !== selectedTag) } : type));
      setSelectedIndex((value) => Math.max(0, value - 1)); setMessage("The selected item will be removed when changes are saved.");
    }
  });

  if (screenMode === "exit-confirm") {
    const choices = ["Save changes", "Discard changes", "Continue editing"];
    return <Box flexDirection="column"><Text color="cyan" bold>{centerLine("Unsaved tag changes", width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{padLine("Choose what to do with your changes.", width)}</Text><Text>{padLine("", width)}</Text>{choices.map((choice, index) => <Text key={choice} inverse={index === exitChoice} color={index === exitChoice ? undefined : "white"}>{padLine(`${index === exitChoice ? ">" : " "} ${choice}`, width)}</Text>)}<Text>{padLine("", width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{rightLine("↑↓ select | Enter confirm | Esc continue editing", width)}</Text></Box>;
  }
  if (screenMode === "destructive-confirm") {
    return <Box flexDirection="column"><Text color="cyan" bold>{centerLine("Confirm tag data removal", width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{padLine("Saving will permanently remove these entry assignments:", width)}</Text><Text>{padLine("", width)}</Text>{removals.map((item, index) => <Text key={`${item.typeName}-${item.tagName}-${index}`} color="red">{padLine(`${item.typeName}${item.tagName ? ` / ${item.tagName}` : ""}: ${item.assignmentCount} assignment(s) across ${item.entryCount} entry/entries`, width)}</Text>)}<Text>{padLine("", width)}</Text><CaretInputLine prefix="Type yes: " value={confirmBuffer} onChange={(value) => { setConfirmBuffer(value); setMessage(""); }} width={width} color="cyan" inputKey="tag-destructive-confirm" /><Text color="red">{padLine(message, width)}</Text><Text>{padLine("", width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{rightLine("Enter confirm | Esc continue editing", width)}</Text></Box>;
  }
  const footer = action !== "none" ? "Enter confirm | Esc cancel edit" : selected.kind === "add-type" ? "↑↓ navigate | Enter add tag type | Esc leave" : selected.kind === "type" ? "↑↓ navigate | Space show/hide | Ctrl+A add tag | Ctrl+R rename | Del remove | Esc leave" : "↑↓ navigate | Ctrl+A add tag | Ctrl+R rename | Del remove | Esc leave";
  useEffect(() => {
    if (!panel) return;
    panel.setNavigationHint(footer);
    return () => panel.setNavigationHint("");
  }, [panel?.setNavigationHint, footer]);
  const lines: Array<{ text: string; color?: string; selected?: boolean }> = [];
  const inner = Math.max(1, width - 4);
  function row(text: string, active = false, color = AUXILIARY_TEXT_COLOR): void {
    lines.push({ text: `│ ${padLine(text, inner)} │`, color: active ? SELECTED_TEXT_COLOR : color, selected: active });
  }
  types.forEach((type, typeIndex) => {
    const active = focused && selected.kind !== "add-type" && selected.typeIndex === typeIndex;
    const border = active ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR;
    lines.push({ text: `┌${"─".repeat(Math.max(1, width - 2))}┐`, color: border });
    row(`${active && selected.kind === "type" ? ">" : " "} ${type.name} [${type.visible ? "shown" : "hidden"}]`, active && selected.kind === "type", "white");
    if (!type.tags.length) row("No tags");
    type.tags.forEach((tag, tagIndex) => {
      const tagActive = focused && selected.kind === "tag" && selected.typeIndex === typeIndex && selected.tagIndex === tagIndex;
      row(`${tagActive ? ">" : " "} ${tag.name}`, tagActive);
    });
    lines.push({ text: `└${"─".repeat(Math.max(1, width - 2))}┘`, color: border });
  });
  lines.push({ text: `+${"-".repeat(Math.max(1, width - 2))}+`, color: AUXILIARY_TEXT_COLOR });
  row(`${focused && selected.kind === "add-type" ? ">" : " "} + Add tag type`, focused && selected.kind === "add-type");
  lines.push({ text: `+${"-".repeat(Math.max(1, width - 2))}+`, color: AUXILIARY_TEXT_COLOR });
  const viewport = Math.max(1, height - (panel ? 9 : 6) - (action !== "none" ? 1 : 0) - (panel && !focused ? 1 : 0));
  const focusedLine = Math.max(0, lines.findIndex((line) => line.selected));
  const firstLine = Math.max(0, Math.min(lines.length - viewport, focusedLine - Math.floor(viewport / 2)));
  return <Box flexDirection="column">{!panel ? <Text color="cyan" bold>{centerLine(`Tags - ${workbook.name}`, width)}</Text> : null}<Text color={AUXILIARY_TEXT_COLOR}>{padLine("Organize tags into types. Changes are staged until you leave Settings.", width)}</Text><Text color={message ? "red" : AUXILIARY_TEXT_COLOR}>{padLine(message, width)}</Text>
    {lines.slice(firstLine, firstLine + viewport).map((line, index) => <Text key={firstLine + index} color={line.color}>{line.text}</Text>)}
    {action !== "none" ? (<CaretInputLine key={`${action}-${safeSelectedIndex}`} prefix={`${action.includes("type") ? "Tag type" : "Tag"} name: `} value={buffer} onChange={(value) => { setBuffer(value); setMessage(""); }}
      width={width}
      focus={focused}
      color="cyan"
      inputKey={`${action}-${safeSelectedIndex}`}
    />
    ) : null}
    {!panel ? (
      <>
        <Text>{padLine("", width)}</Text>
        <Text color={AUXILIARY_TEXT_COLOR}>
          {rightLine(footer, width)}
        </Text>
      </>
    ) : null}
  </Box>;
}
