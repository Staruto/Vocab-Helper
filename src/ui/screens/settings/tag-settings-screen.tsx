import { useEffect, useState } from "react";
import { useInput } from "ink";
import type { TagTypeDraft } from "../../../data/db.js";
import type { KeyHint } from "../../components/hint-bar.js";
import { rowMarker, SETTING_TABLE_WIDTH, SettingEditRow, SettingList, SettingRow, type SettingCell, type SettingLine } from "../../components/setting-rows.js";
import { displayWidth, padLine } from "../../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, SHOWN_TEXT_COLOR } from "../../theme.js";
import { DELETE_HINTS, handleDeleteKey, handleEditKey, handlePanelKey, panelHints, wordCount, type PanelMessage, type SettingsPanel } from "./settings-panel.js";

type TagSelection = { kind: "type"; typeIndex: number } | { kind: "tag"; typeIndex: number; tagIndex: number } | { kind: "add-type" };
type Edit = { kind: "rename" | "add-tag" | "add-type"; value: string };

function sameName(left: string, right: string): boolean { return left.toLocaleLowerCase() === right.toLocaleLowerCase(); }

export function TagSettings({ panel, types, wordsWithTags, onChange }: { panel: SettingsPanel; types: TagTypeDraft[]; wordsWithTags: (typeId: number | undefined, tagId?: number) => number; onChange: (types: TagTypeDraft[]) => void }): JSX.Element {
  const { width, focused } = panel;
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [edit, setEdit] = useState<Edit>();
  /** Number of words that lose tags, while a delete waits for an answer. */
  const [deleting, setDeleting] = useState<number>();
  const [message, setMessage] = useState<PanelMessage>();
  const selections: TagSelection[] = [
    ...types.flatMap((type, typeIndex): TagSelection[] => [{ kind: "type", typeIndex }, ...type.tags.map((_tag, tagIndex): TagSelection => ({ kind: "tag", typeIndex, tagIndex }))]),
    { kind: "add-type" },
  ];
  const safeSelectedIndex = Math.min(selectedIndex, selections.length - 1);
  const selected = selections[safeSelectedIndex];
  const selectedType = selected.kind === "add-type" ? undefined : types[selected.typeIndex];
  const selectedTag = selected.kind === "tag" ? selectedType?.tags[selected.tagIndex] : undefined;
  useEffect(() => { if (selectedIndex !== safeSelectedIndex) setSelectedIndex(safeSelectedIndex); }, [selectedIndex, safeSelectedIndex]);

  function changeType(change: Partial<TagTypeDraft>): void {
    onChange(types.map((type) => type === selectedType ? { ...type, ...change } : type));
  }
  function begin(kind: Edit["kind"]): void {
    setEdit({ kind, value: kind === "rename" ? (selectedTag ?? selectedType)?.name ?? "" : "" }); setMessage(undefined);
  }
  function commitEdit(): void {
    if (!edit) return;
    const name = edit.value.trim();
    const editsTag = edit.kind === "add-tag" || (edit.kind === "rename" && selectedTag !== undefined);
    if (!name) { setMessage({ text: editsTag ? "Tag name is required." : "Tag type name is required.", error: true }); return; }
    if (editsTag && selectedType) {
      if (selectedType.tags.some((tag) => (edit.kind === "add-tag" || tag !== selectedTag) && sameName(tag.name, name))) {
        setMessage({ text: `Tag names in ${selectedType.name} must be unique.`, error: true }); return;
      }
      changeType({ tags: edit.kind === "add-tag" ? [...selectedType.tags, { name }] : selectedType.tags.map((tag) => tag === selectedTag ? { ...tag, name } : tag) });
    } else {
      if (types.some((type) => (edit.kind === "add-type" || type !== selectedType) && sameName(type.name, name))) {
        setMessage({ text: "Tag type names must be unique.", error: true }); return;
      }
      if (edit.kind === "add-type") {
        onChange([...types, { name, visible: false, tags: [] }]);
        setSelectedIndex(selections.length - 1); // The new type takes the place of the add row.
      } else changeType({ name });
    }
    setEdit(undefined); setMessage(undefined);
  }
  function beginDelete(): void {
    if (!selectedType) return;
    setDeleting(selectedTag && selectedTag.id === undefined ? 0 : wordsWithTags(selectedType.id, selectedTag?.id)); setMessage(undefined);
  }
  function confirmDelete(): void {
    setDeleting(undefined);
    if (!selectedType) return;
    if (selectedTag) changeType({ tags: selectedType.tags.filter((tag) => tag !== selectedTag) });
    else onChange(types.filter((type) => type !== selectedType));
    setSelectedIndex(Math.max(0, safeSelectedIndex - 1));
    const { id, name } = selectedTag ?? selectedType;
    setMessage({ text: id === undefined ? `${name} deleted.` : `${name} will be deleted when you save.` });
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
    else if (key.return) begin(selected.kind === "add-type" ? "add-type" : "rename");
    else if (key.delete) beginDelete();
    else if (input === " " || key.leftArrow || key.rightArrow) {
      if (selected.kind === "type" && selectedType) { changeType({ visible: !selectedType.visible }); setMessage(undefined); }
    } else if (key.ctrl || key.meta) return;
    else if (input.toLowerCase() === "a") begin(selectedType ? "add-tag" : "add-type");
    else if (input.toLowerCase() === "d") beginDelete();
  });

  const roomy = width >= SETTING_TABLE_WIDTH;
  const gap = roomy ? "   " : "  ";
  const columnHeading = roomy ? "List column" : "List";
  const visibilityWidth = Math.max(displayWidth(columnHeading), displayWidth("○ hidden"));
  const countWidth = displayWidth("000 tags");
  const names = types.flatMap((type) => [displayWidth(type.name), ...type.tags.map((tag) => displayWidth(tag.name) + 2)]);
  const nameWidth = Math.max(4, Math.min(width - 4 - visibilityWidth - countWidth - gap.length * 2, Math.max(23, ...names)));
  const tableWidth = Math.min(width, Math.max(SETTING_TABLE_WIDTH, 4 + nameWidth + visibilityWidth + countWidth + gap.length * 2));
  const lines: SettingLine[] = [];
  function editLine(before = "", after = ""): SettingLine {
    return { id: "edit", focused: true, element: <SettingEditRow before={before} value={edit?.value ?? ""} inputWidth={nameWidth - before.length} after={after} width={tableWidth} inputKey="tag-edit"
      onChange={(value) => { setEdit((current) => current && { ...current, value }); setMessage(undefined); }} /> };
  }
  function row(id: string, active: boolean, [name, ...cells]: SettingCell[]): SettingLine {
    return { id, focused: active, element: <SettingRow focused={active} danger={deleting !== undefined} width={tableWidth} cells={[{ ...name, text: rowMarker(active) + name.text }, ...cells]} /> };
  }
  types.forEach((type, typeIndex) => {
    if (typeIndex) lines.push({ id: `space-${typeIndex}`, spacer: true });
    const inType = focused && selectedType === type;
    const typeFocused = inType && selected.kind === "type";
    const visibility = gap + padLine(type.visible ? "● shown" : "○ hidden", visibilityWidth);
    const count = `${gap}${type.tags.length} tag${type.tags.length === 1 ? "" : "s"}`;
    lines.push(typeFocused && edit?.kind === "rename" ? editLine("", visibility + count) : row(`type-${typeIndex}`, typeFocused && !edit, [
      { text: padLine(type.name, nameWidth, "middle") },
      { text: visibility, color: type.visible ? SHOWN_TEXT_COLOR : AUXILIARY_TEXT_COLOR },
      { text: count, color: AUXILIARY_TEXT_COLOR },
    ]));
    type.tags.forEach((tag, tagIndex) => {
      const tagFocused = inType && selectedTag === tag;
      lines.push(tagFocused && edit?.kind === "rename" ? editLine("  ") : row(`tag-${typeIndex}-${tagIndex}`, tagFocused && !edit, [{ text: `  ${tag.name}` }]));
    });
    if (inType && edit?.kind === "add-tag") lines.push(editLine("  "));
  });
  if (types.length) lines.push({ id: "space-add", spacer: true });
  const addFocused = focused && selected.kind === "add-type";
  lines.push(addFocused && edit ? editLine("", `${gap}${padLine("○ hidden", visibilityWidth)}${gap}new`) : row("add-type", addFocused, [{ text: "+ Add tag type", color: ACCENT_COLOR }]));

  function describe(): string {
    if (!focused) return "Organize tags into types. A shown type is a column in the word list.";
    if (edit?.kind === "add-type") return "New tag type: type a name, then press Enter.";
    if (!selectedType) return "Add a group of tags, such as a topic or part of speech.";
    if (edit?.kind === "add-tag") return `New tag in ${selectedType.name}: type a name, then press Enter.`;
    if (edit) return `${(selectedTag ?? selectedType).name}: type a new name, then press Enter.`;
    if (deleting !== undefined) {
      const { name, id } = selectedTag ?? selectedType;
      const target = selectedTag || !selectedType.tags.length ? name : `${name} and its ${selectedType.tags.length} tag${selectedType.tags.length === 1 ? "" : "s"}`;
      if (panel.step) return `Delete ${target}?`;
      if (id === undefined) return `Delete ${target}? It has not been saved yet.`;
      return deleting ? `Delete ${target}? ${wordCount(deleting)} will lose ${selectedTag ? "this tag" : "these tags"} when you save.` : `Delete ${target}? No words use ${selectedTag || !selectedType.tags.length ? "it" : "them"}.`;
    }
    return selectedTag ? `${selectedTag.name}: a tag in ${selectedType.name}.`
      : `${selectedType.name}: ${selectedType.visible ? "shown as a column in the word list." : "hidden from the word list."}`;
  }
  const hints: KeyHint[] = [["↑↓ choose", "↑↓"], selectedType ? "Enter rename" : "Enter add"];
  if (selected.kind === "type") hints.push(["Space show/hide", "Space show"]);
  if (selectedType) hints.push("A add tag", "D delete");
  const note = message?.text ?? (edit || deleting !== undefined ? describe() : "");
  if (panel.step) return panel.step.render({ lines, note, danger: message?.error || deleting !== undefined, hints: deleting !== undefined ? DELETE_HINTS : panelHints(panel, hints, edit !== undefined) });
  return <SettingList header={`    ${padLine("Name", nameWidth)}${gap}${padLine(columnHeading, visibilityWidth)}${gap}Tags`} lines={lines}
    detail={message?.text ?? describe()} danger={message?.error || deleting !== undefined}
    hints={deleting !== undefined ? DELETE_HINTS : panelHints(panel, hints, edit !== undefined)} footerRows={width < 80 ? 2 : 1} width={width} height={panel.height} maxRows={panel.maxRows} />;
}
