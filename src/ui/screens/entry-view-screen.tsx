import { useEffect, useRef, useState } from "react";
import { Box, Text, useInput } from "ink";
import { RelatedEntry, WorkbookRow } from "../../data/db.js";
import { vocabularyKey } from "../../domain/import-plan.js";
import { groupSavedWords, savedWordNote, type SavedWord } from "../../domain/saved-words.js";
import { adjacentEntryId, detailNavigationLabel } from "../display/detail-display.js";
import { createAddDetailEditor, createDetailEditor, detailExitChoices, detailEditorKeyAction, saveDetailEditor, updateDetailEditor, DetailEditorState } from "../../state/detail-editor.js";
import { type TtsProvider } from "../../tts/tts.js";
import { ttsTargetForKey } from "../../tts/tts-target.js";
import { useTtsPlayback } from "../use-tts-playback.js";
import { useEntryPage } from "../use-entry-page.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { firstVisibleIndex, moreIndicator, usableRows } from "../viewport.js";
import { backend } from "../services.js";
import { entryMarkHints, toggleReviewSoon, toggleStar } from "../entry-marks.js";
import { padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, ERROR_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { ChoiceRow } from "../components/choice-row.js";
import { EntryDetails } from "../components/entry-details.js";
import { EntryEditor } from "../components/entry-editor.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { playHints } from "../entry-hints.js";

export function EntryViewScreen({ workbook, entryId, editing = false, openedFrom = null, otherWorkbook = false, tts, onCreated, onNavigate, onOpenLink, onCancel, onQuit }: {
  workbook: WorkbookRow; entryId: number | null; editing?: boolean;
  /** The word whose link led here. Esc returns to it. */
  openedFrom?: string | null;
  /** Whether links led to another workbook than the one whose list is open. */
  otherWorkbook?: boolean;
  tts: TtsProvider; onCreated: (entryId: number) => void; onNavigate: (entryId: number) => void; onOpenLink: (target: RelatedEntry) => void; onCancel: () => void; onQuit: () => void;
}): JSX.Element {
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
  const [savedWords] = useState(() => groupSavedWords(backend.listSavedWords(workbook.id)));
  /** Other entries that already have the word that is typed, if saving it would repeat them. */
  function repeatedWords(current: DetailEditorState): SavedWord[] {
    const key = vocabularyKey(current.draft.vocabulary);
    if (current.original && vocabularyKey(current.original.vocabulary) === key) return [];
    return (savedWords.get(key) ?? []).filter((word) => word.entryId !== current.original?.id);
  }
  const page = useEntryPage(workbook, editor?.mode === "view" ? editor.original : null, tagTypes, width);
  const [selectedLink, setSelectedLink] = useState<number | null>(null);
  const selectedLinkRef = useRef(selectedLink);
  function selectLink(next: number | null): void { selectedLinkRef.current = next; setSelectedLink(next); }
  function replaceEditor(next: DetailEditorState): void { editorRef.current = next; setEditor(next); if (next.mode === "cancelled") onCancel(); }
  function dispatch(action: import("../../state/detail-editor.js").DetailEditorAction): void {
    if (editorRef.current) replaceEditor(updateDetailEditor(editorRef.current, action, workbook, tagTypes));
  }
  function applyMark(change: ReturnType<typeof toggleStar>): void {
    replaceEditor(createDetailEditor(change.entry));
    setBoundaryMessage(change.message);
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
    if (action) { setBoundaryMessage(""); selectLink(null); dispatch(action.type === "exit" ? { ...action, repeated: repeatedWords(current).length > 0 } : action); return; }
    if (current.mode !== "view" || entryId === null) return;
    if (!key.ctrl && input.toLowerCase() === "s") { stopAudio(); return; }
    if (!key.ctrl && current.original && workbook.vocabularyLanguageCode && tts.supports(workbook.vocabularyLanguageCode)) {
      const target = ttsTargetForKey(workbook, current.original, input);
      if (target) { playAudio(workbook.vocabularyLanguageCode, target.text); return; }
    }
    if (key.ctrl && input === "t" && current.original) { applyMark(toggleStar(current.original)); return; }
    if (key.ctrl && input === "r" && current.original) { applyMark(toggleReviewSoon(current.original)); return; }
    if (key.escape) { onCancel(); return; }
    const links = page?.links ?? [];
    if (key.tab && links.length) {
      const last = links.length - 1;
      const selected = selectedLinkRef.current;
      selectLink(key.shift ? (selected ? selected - 1 : last) : selected === null || selected === last ? 0 : selected + 1);
      return;
    }
    if (key.return && selectedLinkRef.current !== null) { stopAudio(); onOpenLink(links[selectedLinkRef.current]); return; }
    if (key.leftArrow || key.rightArrow) {
      const direction = key.leftArrow ? "previous" : "next";
      const adjacent = adjacentEntryId(entries, entryId, direction);
      if (adjacent === null) setBoundaryMessage(direction === "previous" ? "Already at the first vocabulary." : "Already at the last vocabulary.");
      else { stopAudio(); setBoundaryMessage(""); onNavigate(adjacent); }
    }
  });
  if (!editor) return <Box flexDirection="column"><Text color={ERROR_COLOR}>{padLine("This vocabulary is no longer available.", width)}</Text><HintBar hints={["Esc back"]} width={width} /></Box>;
  const entry = editor.original;
  const repeated = repeatedWords(editor);
  if (editor.mode === "confirm") {
    return <Box flexDirection="column">
      <PageTitle text="Unsaved vocabulary changes" width={width} />
      {repeated.length ? <Text color={YELLOW_TIER_COLOR}>{padLine(savedWordNote(repeated), width)}</Text>
        : <Text color={AUXILIARY_TEXT_COLOR}>{padLine("Choose what to do with your staged changes.", width)}</Text>}
      <Text>{padLine("", width)}</Text>
      {detailExitChoices(editor).map((choice, index) => <ChoiceRow key={choice.label} text={choice.label} selected={index === editor.exitChoice} width={width} color="white" />)}
      <Text>{padLine("", width)}</Text>
      <HintBar hints={[["↑↓ choose", "↑↓"], "Enter confirm", ["Esc continue editing", "Esc continue"]]} width={width} />
    </Box>;
  }
  if (editor.mode === "tags" && editor.picker) {
    const picker = editor.picker;
    const type = tagTypes.find((type) => type.id === picker.typeId)!;
    const viewport = Math.max(1, height - 6);
    const first = firstVisibleIndex(type.tags.length, picker.cursor, viewport);
    return <Box flexDirection="column">
      <PageTitle text={`${entry?.vocabulary ?? "New Vocabulary"} — ${type.name}`} width={width} />
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine("Select tags. Changes remain staged until saved.", width)}</Text>
      <Text>{padLine("", width)}</Text>
      {type.tags.length ? type.tags.slice(first, first + viewport).map((tag, index) => <ChoiceRow key={tag.id} text={`[${picker.tagIds.includes(tag.id) ? "●" : " "}] ${tag.name}`} selected={first + index === picker.cursor} width={width} color="white" />) : <Text color={AUXILIARY_TEXT_COLOR}>{padLine("No tags configured for this type.", width)}</Text>}
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine(moreIndicator(first, viewport, type.tags.length), width)}</Text>
      <HintBar hints={[["↑↓ choose", "↑↓"], "Space toggle", ["Enter keep and back", "Enter keep"], "Ctrl+S exit", "Esc cancel"]} width={width} />
    </Box>;
  }
  if (editor.mode === "edit") return <Box flexDirection="column">
    <EntryEditor workbook={workbook} entry={entry} tagTypes={tagTypes} width={width} editor={editor} onChange={(value) => dispatch({ type: "change", value })} maxRows={usableRows(height) - 2} />
    {repeated.length && !editor.error ? <Text color={YELLOW_TIER_COLOR}>{padLine(savedWordNote(repeated), width)}</Text> : <Text color={ERROR_COLOR}>{padLine(editor.error, width)}</Text>}
    <HintBar hints={[["↑↓ choose", "↑↓"], "Enter edit tags", "Esc/Ctrl+S exit"]} width={width} />
  </Box>;
  if (!entry || !page) return <Box />;
  const currentIndex = entries.findIndex((item) => item.id === entry.id);
  const neighbors = [
    detailNavigationLabel(entries[currentIndex - 1] ?? null, "previous"),
    detailNavigationLabel(currentIndex >= 0 ? entries[currentIndex + 1] ?? null : null, "next"),
  ] as const;
  const linkHints: KeyHint[] = !page.links.length ? [] : selectedLink === null ? [["Tab linked words", "Tab links"]]
    : [...(page.links.length > 1 ? ["Tab next link"] : []), [`Enter open ${page.links[selectedLink].vocabulary}`, "Enter open"]];
  return <Box flexDirection="column">
    <EntryDetails title={{ vocabulary: entry.vocabulary, neighbors, note: otherWorkbook ? workbook.name : undefined }} page={page} width={width} selectedLink={selectedLink} maxRows={usableRows(height) - 1 - (boundaryMessage ? 1 : 0) - (audioMessage ? 1 : 0)} />
    {boundaryMessage ? <Text color={AUXILIARY_TEXT_COLOR}>{padLine(boundaryMessage, width)}</Text> : null}
    {audioMessage ? <Text color={ERROR_COLOR}>{padLine(audioMessage, width)}</Text> : null}
    <HintBar hints={[["←→ words", "←→"], ...linkHints, ...playHints(workbook, entry, tts), ...entryMarkHints(entry), "Ctrl+E edit", openedFrom ? [`Esc back to ${openedFrom}`, "Esc back"] : "Esc back"]} width={width} />
  </Box>;
}
