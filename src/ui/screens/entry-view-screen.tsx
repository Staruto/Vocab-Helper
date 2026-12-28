import { useEffect, useRef, useState } from "react";
import { Box, Text, useInput } from "ink";
import { EntryRow, WorkbookRow } from "../../data/db.js";
import { calendarDay } from "../../domain/calendar.js";
import { adjacentEntryId, detailNavigationLabel } from "../display/detail-display.js";
import { createAddDetailEditor, createDetailEditor, detailExitChoices, detailEditorKeyAction, saveDetailEditor, updateDetailEditor, DetailEditorState } from "../../state/detail-editor.js";
import { type TtsProvider } from "../../tts/tts.js";
import { ttsHint, ttsTargetForKey } from "../../tts/tts-target.js";
import { useTtsPlayback } from "../use-tts-playback.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { firstVisibleIndex, moreIndicator, usableRows } from "../viewport.js";
import { backend } from "../services.js";
import { padLine, centerLine, truncate } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";
import { EntryDetails } from "../components/entry-details.js";
import { hintLines, type KeyHint } from "../components/setting-rows.js";

export function EntryViewScreen({ workbook, entryId, editing = false, tts, onCreated, onNavigate, onCancel, onQuit }: { workbook: WorkbookRow; entryId: number | null; editing?: boolean; tts: TtsProvider; onCreated: (entryId: number) => void; onNavigate: (entryId: number) => void; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { width, height } = useTerminalSize();
  const [boundaryMessage, setBoundaryMessage] = useState("");
  const { message: audioMessage, stop: stopAudio, play: playAudio } = useTtsPlayback(tts);
  const [entries, setEntries] = useState(() => backend.listEntries(workbook.id));
  const [tagTypes] = useState(() => backend.listTagTypes(workbook.id));
  const [editor, setEditor] = useState(() => {
    if (entryId === null) return createAddDetailEditor(workbook);
    const entry = backend.getEntry(entryId);
    return entry && entry.workbookId === workbook.id ? createDetailEditor(entry, editing) : null;
  });
  const editorRef = useRef(editor);
  function replaceEditor(next: DetailEditorState): void { editorRef.current = next; setEditor(next); if (next.mode === "cancelled") onCancel(); }
  function dispatch(action: import("../../state/detail-editor.js").DetailEditorAction): void {
    if (editorRef.current) replaceEditor(updateDetailEditor(editorRef.current, action, workbook, tagTypes));
  }
  function toggleStar(entry: EntryRow): void {
    try {
      const saved = backend.setStarred(entry.id, !entry.starred);
      replaceEditor(createDetailEditor(saved));
      const nextTest = `Next test: ${calendarDay(saved.nextTestDeadline ?? "")}.`;
      setBoundaryMessage(saved.starred ? `Starred. ${nextTest} A mistake removes the star.` : `Star removed. ${nextTest}`);
    } catch (caught) {
      setBoundaryMessage(caught instanceof Error ? caught.message : "Could not change the star.");
    }
  }
  function toggleReviewSoon(entry: EntryRow): void {
    try {
      const saved = backend.setReviewSoon(entry.id, !entry.reviewSoon);
      replaceEditor(createDetailEditor(saved));
      const nextTest = `Next test: ${calendarDay(saved.nextTestDeadline ?? "")}`;
      setBoundaryMessage(saved.reviewSoon ? `Marked to review soon. ${nextTest}, before other words.` : `Mark removed. ${nextTest}.`);
    } catch (caught) {
      setBoundaryMessage(caught instanceof Error ? caught.message : "Could not change the mark.");
    }
  }
  useEffect(() => { stopAudio(); }, [entryId, editing, tts]);
  useInput((input, key) => {
    if (key.ctrl && input === "c") { onQuit(); return; }
    const current = editorRef.current;
    if (!current) { if (key.escape) onCancel(); return; }
    const action = detailEditorKeyAction(current.mode, input, key);
    if (action === "confirmChoice") {
      const choice = detailExitChoices(current)[current.exitChoice];
      if (choice.action === "save") {
        const saved = saveDetailEditor(current, workbook, (draft, options) => current.original
          ? backend.updateEntry(current.original.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds, options)
          : backend.addEntry(workbook.id, draft.vocabulary, draft.meanings[0], draft.meanings, draft.attributes, draft.tagIds));
        replaceEditor(saved);
        if (saved.mode === "view" && saved.original) {
          setEntries(backend.listEntries(workbook.id));
          if (!current.original) onCreated(saved.original.id);
        }
      } else dispatch({ type: choice.action });
      return;
    }
    if (action) { setBoundaryMessage(""); dispatch(action); return; }
    if (current.mode !== "view" || entryId === null) return;
    if (!key.ctrl && input.toLowerCase() === "s") { stopAudio(); return; }
    if (!key.ctrl && current.original && workbook.vocabularyLanguageCode && tts.supports(workbook.vocabularyLanguageCode)) {
      const target = ttsTargetForKey(workbook, current.original, input);
      if (target) { playAudio(workbook.vocabularyLanguageCode, target.text); return; }
    }
    if (key.ctrl && input === "t" && current.original) { toggleStar(current.original); return; }
    if (key.ctrl && input === "r" && current.original) { toggleReviewSoon(current.original); return; }
    if (key.escape) { onCancel(); return; }
    if (key.leftArrow || key.rightArrow) {
      const direction = key.leftArrow ? "previous" : "next";
      const adjacent = adjacentEntryId(entries, entryId, direction);
      if (adjacent === null) setBoundaryMessage(direction === "previous" ? "Already at the first vocabulary." : "Already at the last vocabulary.");
      else { stopAudio(); setBoundaryMessage(""); onNavigate(adjacent); }
    }
  });
  if (!editor) return <Box flexDirection="column"><Text color="red">{padLine("This vocabulary is no longer available.", width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{padLine("Esc returns to the vocabulary list.", width)}</Text></Box>;
  const entry = editor.original;
  if (editor.mode === "confirm") {
    return <Box flexDirection="column">
      <Text color="cyan" bold>{centerLine("Unsaved vocabulary changes", width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine("Choose what to do with your staged changes.", width)}</Text>
      <Text>{padLine("", width)}</Text>
      {detailExitChoices(editor).map((choice, index) => <Text key={choice.label} color={index === editor.exitChoice ? "black" : "white"} backgroundColor={index === editor.exitChoice ? "white" : undefined}>{padLine(`${index === editor.exitChoice ? ">" : " "} ${choice.label}`, width)}</Text>)}
      <Text>{padLine("", width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine("↑↓ select | Enter confirm | Esc continue editing", width)}</Text>
    </Box>;
  }
  if (editor.mode === "tags" && editor.picker) {
    const picker = editor.picker;
    const type = tagTypes.find((type) => type.id === picker.typeId)!;
    const viewport = Math.max(1, height - 6);
    const first = firstVisibleIndex(type.tags.length, picker.cursor, viewport);
    return <Box flexDirection="column">
      <Text color="cyan" bold>{centerLine(`${entry?.vocabulary ?? "New Vocabulary"} — ${type.name}`, width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine("Select tags. Changes remain staged until saved.", width)}</Text>
      <Text>{padLine("", width)}</Text>
      {type.tags.length ? type.tags.slice(first, first + viewport).map((tag, index) => <Text key={tag.id} color={first + index === picker.cursor ? "black" : "white"} backgroundColor={first + index === picker.cursor ? "white" : undefined}>{padLine(`${first + index === picker.cursor ? ">" : " "} [${picker.tagIds.includes(tag.id) ? "●" : " "}] ${tag.name}`, width)}</Text>) : <Text color={AUXILIARY_TEXT_COLOR}>{padLine("No tags configured for this type.", width)}</Text>}
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine(moreIndicator(first, viewport, type.tags.length), width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR} italic>{padLine("↑↓ select | Space toggle | Enter stage and back | Esc cancel | Ctrl+S exit", width)}</Text>
    </Box>;
  }
  if (editor.mode === "edit") return <Box flexDirection="column">
    <EntryDetails workbook={workbook} entry={entry} tagTypes={tagTypes} width={width} showVocabulary editor={editor} onChange={(value) => dispatch({ type: "change", value })} maxRows={usableRows(height) - 2} />
    <Text color="red">{padLine(editor.error, width)}</Text>
    <Text color={AUXILIARY_TEXT_COLOR} italic>{padLine("↑↓ rows | Enter edit tags | Esc / Ctrl+S exit", width)}</Text>
  </Box>;
  if (!entry) return <Box />;
  const currentIndex = entries.findIndex((item) => item.id === entry.id);
  const previousEntry = currentIndex > 0 ? entries[currentIndex - 1] : null;
  const nextEntry = currentIndex >= 0 && currentIndex + 1 < entries.length ? entries[currentIndex + 1] : null;
  const navigationHalfWidth = Math.max(1, Math.floor(width / 2) - 2);
  const previousLabel = previousEntry ? `← ${truncate(previousEntry.vocabulary, Math.max(1, navigationHalfWidth - 2))}` : detailNavigationLabel(null, "previous");
  const nextLabel = nextEntry ? `${truncate(nextEntry.vocabulary, Math.max(1, navigationHalfWidth - 2))} →` : detailNavigationLabel(null, "next");
  const starHint = entry.tier === "green" ? `Ctrl+T ${entry.starred ? "unstar" : "star"}` : null;
  const playHint = ttsHint(workbook, (code) => tts.supports(code));
  const hints: KeyHint[] = [
    ...(playHint ? [[playHint, "P/1-5 play | S stop"] as const] : []),
    ...(starHint ? [starHint] : []),
    ...(entry.lastTested && !entry.starred ? [entry.reviewSoon ? "Ctrl+R unmark" : ["Ctrl+R review soon", "Ctrl+R soon"] as const] : []),
    "Ctrl+E edit", "Esc back",
  ];
  return <Box flexDirection="column">
    <EntryDetails workbook={workbook} entry={entry} tagTypes={tagTypes} width={width} showVocabulary maxRows={usableRows(height) - 2 - (boundaryMessage ? 1 : 0) - (audioMessage ? 1 : 0)} />
    {boundaryMessage ? <Text color={AUXILIARY_TEXT_COLOR}>{padLine(boundaryMessage, width)}</Text> : null}
    {audioMessage ? <Text color="red">{padLine(audioMessage, width)}</Text> : null}
    <Text color={AUXILIARY_TEXT_COLOR} italic>{centerLine(hintLines(hints, width)[0], width)}</Text>
    <Box width={width} justifyContent="space-between"><Text>{previousLabel}</Text><Text>{nextLabel}</Text></Box>
  </Box>;
}
