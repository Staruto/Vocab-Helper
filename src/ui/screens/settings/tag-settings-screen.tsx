import { useEffect, useState } from "react";
import { useInput } from "ink";
import type { TagTypeDraft } from "../../../data/db.js";
import type { KeyHint } from "../../components/hint-bar.js";
import { rowMarker, SETTING_TABLE_WIDTH, SettingEditRow, SettingList, SettingRow, type SettingCell, type SettingLine } from "../../components/setting-rows.js";
import { displayWidth, padLine } from "../../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, SHOWN_TEXT_COLOR } from "../../theme.js";
import { DELETE_HINTS, handleDeleteKey, handleEditKey, handlePanelKey, panelHints, wordCount, type PanelMessage, type SettingsPanel } from "./settings-panel.js";

/** A type, one of its tags, or a row that adds: a tag when it has a type, and a type otherwise. */
type TagSelection = { type?: TagTypeDraft; tag?: TagTypeDraft["tags"][number]; adds?: boolean };

function sameName(left: string, right: string): boolean { return left.toLocaleLowerCase() === right.toLocaleLowerCase(); }

export function TagSettings({ panel, types, wordsWithTags, onChange }: { panel: SettingsPanel; types: TagTypeDraft[]; wordsWithTags: (typeId: number | undefined, tagId?: number) => number; onChange: (types: TagTypeDraft[]) => void }): JSX.Element {
  const { width, focused } = panel;
  const [selectedIndex, setSelectedIndex] = useState(0);
  /** The name being typed in the selected row. */
  const [edit, setEdit] = useState<string>();
  /** Number of words that lose tags, while a delete waits for an answer. */
  const [deleting, setDeleting] = useState<number>();
  const [message, setMessage] = useState<PanelMessage>();
  const selections: TagSelection[] = [
    ...types.flatMap((type): TagSelection[] => [{ type }, ...type.tags.map((tag) => ({ type, tag })), { type, adds: true }]),
    { adds: true },
  ];
  const safeSelectedIndex = Math.min(selectedIndex, selections.length - 1);
  const { type: selectedType, tag: selectedTag, adds } = selections[safeSelectedIndex];
  useEffect(() => { if (selectedIndex !== safeSelectedIndex) setSelectedIndex(safeSelectedIndex); }, [selectedIndex, safeSelectedIndex]);

  function changeType(change: Partial<TagTypeDraft>): void {
    onChange(types.map((type) => type === selectedType ? { ...type, ...change } : type));
  }
  function changeEdit(value?: string): void { setEdit(value); setMessage(undefined); }
  function commitEdit(): void {
    const name = edit?.trim();
    const tagOf = selectedTag || adds ? selectedType : undefined; // The type of the named tag; without one, the name is for a type.
    if (!name) { setMessage({ text: tagOf ? "Tag name is required." : "Tag type name is required.", error: true }); return; }
    const others = tagOf ? tagOf.tags.filter((tag) => tag !== selectedTag) : types.filter((type) => type !== selectedType);
    if (others.some((other) => sameName(other.name, name))) {
      setMessage({ text: tagOf ? `Tag names in ${tagOf.name} must be unique.` : "Tag type names must be unique.", error: true }); return;
    }
    if (!adds) changeType(tagOf ? { tags: tagOf.tags.map((tag) => tag === selectedTag ? { ...tag, name } : tag) } : { name });
    else if (tagOf) {
      changeType({ tags: [...tagOf.tags, { name }] });
      setSelectedIndex(safeSelectedIndex + 1); // Stays on the add row, for the next tag.
    } else onChange([...types, { name, visible: false, tags: [] }]); // The new type takes the place of the add row.
    changeEdit();
  }
  function beginDelete(): void {
    if (!selectedType || adds) return;
    setDeleting(selectedTag && selectedTag.id === undefined ? 0 : wordsWithTags(selectedType.id, selectedTag?.id)); setMessage(undefined);
  }
  function confirmDelete(): void {
    setDeleting(undefined);
    if (!selectedType) return;
    if (selectedTag) {
      changeType({ tags: selectedType.tags.filter((tag) => tag !== selectedTag) });
      setSelectedIndex(safeSelectedIndex - 1);
    } else onChange(types.filter((type) => type !== selectedType)); // The next type, or the add row, takes its place.
    const { id, name } = selectedTag ?? selectedType;
    setMessage({ text: id === undefined ? `${name} deleted.` : `${name} will be deleted when you save.` });
  }

  useInput((input, key) => {
    if (!focused) return;
    if (edit !== undefined) { handleEditKey(input, key, { commit: commitEdit, cancel: () => changeEdit(), clear: () => changeEdit(""), say: setMessage }); return; }
    if (deleting !== undefined) { handleDeleteKey(input, key, { confirm: confirmDelete, cancel: () => setDeleting(undefined) }); return; }
    if (handlePanelKey(panel, input, key)) { setMessage(undefined); return; }
    panel.setNotice();
    if (key.upArrow) { setMessage(undefined); if (safeSelectedIndex === 0) panel.onTop(); else setSelectedIndex(safeSelectedIndex - 1); }
    else if (key.downArrow) { setMessage(undefined); setSelectedIndex(Math.min(selections.length - 1, safeSelectedIndex + 1)); }
    else if (key.return) changeEdit(adds ? "" : (selectedTag ?? selectedType)?.name);
    else if (key.delete) beginDelete();
    else if (input === " " || key.leftArrow || key.rightArrow) {
      if (selectedType && !selectedTag && !adds) { changeType({ visible: !selectedType.visible }); setMessage(undefined); }
    } else if (!key.ctrl && !key.meta && input.toLowerCase() === "d") beginDelete();
  });

  const roomy = width >= SETTING_TABLE_WIDTH;
  const gap = roomy ? "   " : "  ";
  const columnHeading = roomy ? "List column" : "List";
  const visibilityWidth = Math.max(displayWidth(columnHeading), displayWidth("○ hidden"));
  const countWidth = displayWidth("000 tags");
  const names = types.flatMap((type) => [displayWidth(type.name), ...type.tags.map((tag) => displayWidth(tag.name) + 2)]);
  const nameWidth = Math.max(4, Math.min(width - 4 - visibilityWidth - countWidth - gap.length * 2, Math.max(23, ...names)));
  const tableWidth = Math.min(width, Math.max(SETTING_TABLE_WIDTH, 4 + nameWidth + visibilityWidth + countWidth + gap.length * 2));
  const lines = selections.flatMap(({ type, tag, adds }, index): SettingLine[] => {
    const active = focused && index === safeSelectedIndex;
    const indent = tag || (type && adds) ? "  " : "";
    const visibility = gap + padLine(type?.visible ? "● shown" : "○ hidden", visibilityWidth);
    const count = gap + (type ? `${type.tags.length} tag${type.tags.length === 1 ? "" : "s"}` : "new");
    const [name, ...cells]: SettingCell[] = adds ? [{ text: `+ Add ${type?.name ?? "tag type"}`, color: ACCENT_COLOR }] : tag ? [{ text: tag.name }] : [
      { text: padLine(type?.name ?? "", nameWidth, "middle") },
      { text: visibility, color: type?.visible ? SHOWN_TEXT_COLOR : AUXILIARY_TEXT_COLOR },
      { text: count, color: AUXILIARY_TEXT_COLOR },
    ];
    const line: SettingLine = { id: `row-${index}`, focused: active, element: active && edit !== undefined
      ? <SettingEditRow before={indent} value={edit} inputWidth={nameWidth - indent.length} after={indent ? "" : visibility + count} width={tableWidth} inputKey="tag-edit" onChange={changeEdit} />
      : <SettingRow focused={active} danger={deleting !== undefined} width={tableWidth} cells={[{ ...name, text: rowMarker(active) + indent + name.text }, ...cells]} /> };
    return index && !indent ? [{ id: `space-${index}`, spacer: true }, line] : [line];
  });

  function describe(): string {
    if (!focused) return "Organize tags into types. A shown type is a column in the word list.";
    if (!selectedType) return edit === undefined ? "Add a group of tags, such as a topic or part of speech." : "New tag type: type a name, then press Enter.";
    if (adds) return edit === undefined ? `Add a tag to ${selectedType.name}.` : `New tag in ${selectedType.name}: type a name, then press Enter.`;
    if (edit !== undefined) return `${(selectedTag ?? selectedType).name}: type a new name, then press Enter.`;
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
  const hints: KeyHint[] = [["↑↓ choose", "↑↓"], adds ? "Enter add" : "Enter rename"];
  if (!adds && !selectedTag) hints.push(["Space show/hide", "Space show"]);
  if (!adds) hints.push("D delete");
  const note = message?.text ?? (edit !== undefined || deleting !== undefined ? describe() : "");
  if (panel.step) return panel.step.render({ lines, note, danger: message?.error || deleting !== undefined, hints: deleting !== undefined ? DELETE_HINTS : panelHints(panel, hints, edit !== undefined) });
  return <SettingList header={`    ${padLine("Name", nameWidth)}${gap}${padLine(columnHeading, visibilityWidth)}${gap}Tags`} lines={lines}
    detail={message?.text ?? describe()} danger={message?.error || deleting !== undefined}
    hints={deleting !== undefined ? DELETE_HINTS : panelHints(panel, hints, edit !== undefined)} footerRows={width < 80 ? 2 : 1} width={width} height={panel.height} maxRows={panel.maxRows} />;
}
