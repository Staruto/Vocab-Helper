import React, { useEffect, useMemo, useRef, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { type EntryRow, WorkbookRow } from "../../data/db.js";
import { ChoiceRow } from "../components/choice-row.js";
import { CaretInputLine, useDeleteKeyCheck } from "../components/text-input.js";
import { LIST_ORDER_OPTIONS, listOrderSummary } from "../../domain/list-order.js";
import { restoreListPosition, type VocabularyListContext, type VocabularyListFocus } from "../../state/list-navigation.js";
import { buildWorkbookProgress } from "../display/workbook-display.js";
import { otherMatchesNote } from "../display/search-display.js";
import { vocabularyScreenLayout } from "../display/vocabulary-layout.js";
import { groupSavedWords } from "../../domain/saved-words.js";
import { createInitialState, findListedEntry, searchMatches, type UiMode, update as updateOrchestration, visibleListEntries } from "../../state/orchestration.js";
import { runTransitionEffects } from "../../state/ink-orchestration.js";
import { backend, orchestrationCapabilities } from "../services.js";
import { pictureFor, pictureProblem } from "../pictures/pictures.js";
import { buildCommandSuggestions, getCommandPrefix, buildSuggestionLines, normalizeCommand, buildHelpLines } from "../commands.js";
import { buildTableLayout, clampPageIndex, getPageCount, VocabularyTableBorder, VocabularyTableHeader, VocabularyTableRow } from "../components/vocabulary-table.js";
import { ProgressText } from "../components/progress-text.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle, TitleText } from "../components/page-title.js";
import { entryMarkHints, toggleReviewSoon, toggleStar } from "../entry-marks.js";
import { ImportScreen } from "./import-screen.js";
import { ImportTextScreen } from "./import-text-screen.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, TABLE_LINE_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { centerLine, displayWidth, padLine, rightLine, wrapText } from "../text-layout.js";

type VocabularyScreenProps = {
  workbook: WorkbookRow;
  initialListContext?: VocabularyListContext;
  /** Keeps pasted import text while other screens are open. */
  importDraft: React.MutableRefObject<string>;
  onBackToMenu: () => void;
  onQuit: () => void;
  onOpenSettings: () => void;
  onOpenTags: () => void;
  onOpenProfile: () => void;
  onAddEntry: () => void;
  onViewEntry: (entry: Pick<EntryRow, "id" | "workbookId">, editing: boolean, listContext: VocabularyListContext) => void;
  onStartPractice: (count?: number | "pictures") => void;
};

const SEARCH_BOX_WIDTH = 48;
const MIN_SEARCH_BOX_WIDTH = 28;
const SEARCH_PLACEHOLDERS = ["Search words, meanings, tags", "Search words"];
const WIDE_SEARCH_PLACEHOLDERS = ["Search other workbooks too", "Search all"];
const MAX_MESSAGE_ROWS = 4;
const MESSAGE_COLORS = { info: undefined, question: YELLOW_TIER_COLOR, error: DANGER_COLOR };

type HintContext = { mode: UiMode; inputFocus: VocabularyListFocus; paletteActive: boolean; hasCommandText: boolean; searchDraft: string; searching: boolean; hasResults: boolean; /** Whether Tab adds the other workbooks to the search, or leaves them out again. */ scopeSwitch: "add" | "leave" | null; selectedEntry?: EntryRow };

/** The keys that work right now. This is the only place the page lists them. */
function buildKeyHints({ mode, inputFocus, paletteActive, hasCommandText, searchDraft, searching, hasResults, scopeSwitch, selectedEntry }: HintContext): KeyHint[] {
  const scopeHints: KeyHint[] = scopeSwitch ? [scopeSwitch === "add" ? ["Tab other workbooks", "Tab others"] : ["Tab only this workbook", "Tab this workbook"]] : [];
  if (mode.kind === "listOrder") return mode.saving ? ["Saving list order..."] : ["↑↓ choose", "Enter apply", "Esc cancel"];
  if (mode.kind === "importLoading") return ["Esc cancel"];
  if (mode.kind === "delete") return ["Y delete", "Esc keep"];
  if (mode.kind !== "command") return ["Enter load", "Ctrl+U clear", "Esc cancel"];
  if (paletteActive) return ["↑↓ choose", "Enter run", "Esc clear"];
  if (hasCommandText) return ["Enter run", "Esc clear"];
  if (inputFocus === "search") return [...(searchDraft && hasResults ? ["Enter first result"] : []), ...(hasResults ? ["↑ list"] : []), "↓ commands", ...scopeHints, searchDraft ? "Esc clear search" : "Esc leave search"];
  return [...(selectedEntry ? ["Enter details", ...entryMarkHints(selectedEntry), "Del delete"] : ["↑ search box"]), ...scopeHints, "/ commands", searching ? "Esc clear search" : "Esc menu"];
}

/** The workbook, always in the center like every other title, and today's progress. Narrow terminals drop the bar first, then the count. */
function ScreenHeader({ workbook, showProgress, width }: { workbook: WorkbookRow; showProgress: boolean; width: number }): JSX.Element {
  const { bar, label, color } = buildWorkbookProgress(workbook);
  const title = centerLine(workbook.name, width).trimEnd();
  const space = width - displayWidth(title);
  const progress = showProgress ? [...(bar.trim() ? [`${label} ${bar}`] : []), label].find((text) => displayWidth(text) + 2 <= space) ?? "" : "";
  return <Text><TitleText>{title}</TitleText>{" ".repeat(space - displayWidth(progress))}<ProgressText text={progress} color={color} /></Text>;
}

export function VocabularyScreen({ workbook, initialListContext, importDraft, onBackToMenu, onQuit, onOpenSettings, onOpenTags, onOpenProfile, onAddEntry, onViewEntry, onStartPractice }: VocabularyScreenProps): JSX.Element {
  const { stdout } = useStdout();
  const [width, setWidth] = useState(() => stdout?.columns ?? 80);
  const [rows, setRows] = useState(() => stdout?.rows ?? 24);
  const [orchestration, setOrchestration] = useState(() => {
    const initial = createInitialState(backend.getWorkbook(workbook.id) ?? workbook, orchestrationCapabilities.reads.listEntries(workbook.id), orchestrationCapabilities.reads.listTagTypes(workbook.id), vocabularyScreenLayout(rows).pageSize, groupSavedWords(backend.listSavedWords(workbook.id)), orchestrationCapabilities.reads.listOtherWorkbooks(workbook.id));
    initial.importDraft = importDraft.current;
    if (!initialListContext) return initial;
    const { activeSearchQuery, searchOthers, commandBuffer } = initialListContext;
    const restored = { ...initial, activeSearchQuery, searchOthers, commandBuffer, otherWords: activeSearchQuery && initial.otherWorkbooks.length ? orchestrationCapabilities.reads.listOtherWords(workbook.id) : null };
    return { ...restored, ...restoreListPosition(visibleListEntries(restored), initialListContext, initial.pageSize) };
  });
  const { entries, otherWorkbooks, otherWords, pageIndex, pageSize, mode, commandBuffer: buffer, activeSearchQuery, searchOthers, inputFocus, selectedEntryId, commandForSelected, message } = orchestration;
  const orchestrationRef = useRef(orchestration);
  const [searchDraft, setSearchDraft] = useState(initialListContext?.searchDraft ?? "");
  const [suggestionIndex, setSuggestionIndex] = useState(0);
  const [helpOffset, setHelpOffset] = useState(0);
  const [tierColorsEnabled] = useState(() => backend.getTierColorsEnabled());
  const [listStarsEnabled] = useState(() => backend.getListStarsEnabled());
  const [listReviewMarksEnabled] = useState(() => backend.getListReviewMarksEnabled());
  const [tierSelectionEnabled] = useState(() => backend.getTierSelectionEnabled());
  const [workbookProgressEnabled] = useState(() => backend.getWorkbookProgressEnabled());
  const tagTypes = orchestration.tagTypes;
  const matches = useMemo(() => searchMatches({ workbook, entries, tagTypes, otherWords, activeSearchQuery }), [workbook, entries, tagTypes, otherWords, activeSearchQuery]);
  const visibleEntries = useMemo(() => searchOthers ? [...matches.own, ...matches.others] : matches.own, [matches, searchOthers]);
  const listsOthers = searchOthers && activeSearchQuery !== "";
  const textInputActive = (mode.kind === "command" && inputFocus === "command") || mode.kind === "importPath";
  const textInputKey = mode.kind;

  useEffect(() => {
    if (!stdout) {
      return;
    }

    const onResize = () => {
      setWidth(stdout.columns ?? 80);
      const nextRows = stdout.rows ?? 24;
      // Repaginate first so no frame combines the new height with the old page position.
      dispatchIntent({ type: "pageSizeChanged", pageSize: vocabularyScreenLayout(nextRows).pageSize });
      setRows(nextRows);
    };

    stdout.on("resize", onResize);
    return () => {
      stdout.off("resize", onResize);
    };
  }, [stdout]);

  function syncOrchestration(next: ReturnType<typeof createInitialState>): void {
    orchestrationRef.current = next;
    importDraft.current = next.importDraft;
    setOrchestration(next);
  }

  function setBuffer(value: string): void {
    dispatchIntent({ type: "commandChanged", buffer: value });
  }

  function showError(text: string): void {
    dispatchIntent({ type: "messageShown", message: { text, tone: "error" } });
  }

  function changeSelectedMark(toggle: typeof toggleStar): void {
    const current = orchestrationRef.current;
    const selected = findListedEntry(current, current.selectedEntryId);
    if (!selected) return;
    const change = toggle(selected);
    // A mark changes no value, and those of another workbook's word are kept under the fields of this one.
    const changed = { ...change.entry, meanings: selected.meanings, attributes: selected.attributes };
    const replace = (words: EntryRow[]) => words.map((entry) => entry.id === selected.id ? changed : entry);
    syncOrchestration({ ...current, entries: replace(current.entries), otherWords: current.otherWords && { ...current.otherWords, entries: replace(current.otherWords.entries) }, message: { text: change.listMessage, tone: change.failed ? "error" : "info" } });
  }

  function openEntry(entry: EntryRow, editing = false, consumeCommand = false): void {
    const current = orchestrationRef.current;
    onViewEntry(entry, editing, {
      activeSearchQuery: current.activeSearchQuery, searchDraft, searchOthers: current.searchOthers,
      commandBuffer: consumeCommand ? "" : current.commandBuffer,
      pageIndex: current.pageIndex, selectedEntryId: current.selectedEntryId, inputFocus: current.commandForSelected ? "table" : current.inputFocus,
    });
  }

  function dispatchIntent(intent: import("../../state/orchestration.js").Intent): void {
    const transition = updateOrchestration(orchestrationRef.current, intent);
    syncOrchestration(transition.state);
    void runTransitionEffects(transition.effects, transition.state, orchestrationCapabilities).then((results) => {
      for (const result of results) dispatchIntent(result);
    });
  }

  const commandSuggestions = useMemo(() => buildCommandSuggestions(buffer), [buffer]);
  const commandSuggestionIndex = commandSuggestions.length === 0 ? 0 : Math.min(suggestionIndex, commandSuggestions.length - 1);
  const commandPaletteActive = mode.kind === "command" && inputFocus === "command" && getCommandPrefix(buffer) !== null;
  const hasCommandText = mode.kind === "command" && inputFocus === "command" && buffer.length > 0;
  const messageLines = message ? message.text.split("\n").flatMap((line) => wrapText(line, width)).slice(0, MAX_MESSAGE_ROWS) : [];
  const layout = vocabularyScreenLayout(rows, commandPaletteActive ? "palette" : mode.kind === "listOrder" ? "listOrder" : "status", messageLines.length);
  const { suggestionRows } = layout;
  const commandSuggestionScrollOffset = commandSuggestions.length <= suggestionRows
    ? 0
    : Math.min(
        Math.max(0, commandSuggestionIndex - suggestionRows + 1),
        commandSuggestions.length - suggestionRows,
      );
  const helpLines = buildHelpLines();
  const helpRows = Math.max(1, rows - 4); // Title, blank row, footer, and the row Ink needs free.
  const maxHelpOffset = Math.max(0, helpLines.length - helpRows);
  const safeHelpOffset = Math.min(helpOffset, maxHelpOffset);
  const suggestionLines = useMemo(
    () => buildSuggestionLines(commandSuggestions, commandSuggestionIndex, width, commandSuggestionScrollOffset, suggestionRows),
    [commandSuggestions, commandSuggestionIndex, commandSuggestionScrollOffset, suggestionRows, width],
  );

  useEffect(() => {
    if (mode.kind !== "command") {
      setSuggestionIndex(0);
      return;
    }

    setSuggestionIndex(0);
  }, [buffer, mode.kind, commandSuggestions.length]);

  function changeSearch(draft: string): void {
    setSearchDraft(draft);
    dispatchIntent({ type: "searchChanged", query: draft });
  }

  /** Every new search starts in this workbook. */
  function clearSearch(): void {
    setSearchDraft("");
    dispatchIntent({ type: "searchCleared" });
  }

  function cancelActiveMode(): void {
    dispatchIntent({ type: "modeCancelled" });
    setSuggestionIndex(0);
  }

  /** The word a command acts on: the one with the typed ID, or else the selected one. */
  function commandEntry(command: string, id: string | undefined): EntryRow | null {
    const current = orchestrationRef.current;
    if (id === undefined && !current.commandForSelected) {
      syncOrchestration({ ...current, commandBuffer: `/${command} `, message: { text: `Choose a word in the list first, or type its ID${command === "export" ? " or all" : ""} here.`, tone: "error" } });
      return null;
    }
    const entryId = id === undefined ? current.selectedEntryId : Number(id.replace(/^#/, ""));
    const entry = findListedEntry(current, entryId) ?? null;
    if (!entry) showError(`Entry #${id?.replace(/^#/, "") ?? entryId} was not found.`);
    return entry;
  }

  function submitHighlightedCommand(): void {
    const highlighted = commandSuggestions[commandSuggestionIndex];
    if (!highlighted) {
      return;
    }

    setSuggestionIndex(0);
    submitCommand(`/${highlighted.name}`);
  }

  function autocompleteHighlightedCommand(): void {
    const highlighted = commandSuggestions[commandSuggestionIndex];
    if (!highlighted) {
      return;
    }

    setBuffer(`/${highlighted.name} `);
  }

  function submitCommand(raw: string): void {
    const parts = normalizeCommand(raw);
    if (parts.length === 0) {
      return;
    }

    const [command, ...args] = parts;
    const lower = command.toLowerCase();

    if (lower === "setting" || lower === "settings") { onOpenSettings(); return; }
    if (lower === "tag" || lower === "tags") { onOpenTags(); return; }
    if (lower === "profile") {
      if (args.length > 0) { showError("Usage: /profile"); return; }
      onOpenProfile();
      return;
    }
    if (lower === "help") {
      setHelpOffset(0);
      dispatchIntent({ type: "commandSubmitted", raw: "/help" });
      return;
    }

    if (lower === "export" && args[0] && !/^#?\d+$/.test(args[0])) {
      if (args[0].toLowerCase() !== "all") { showError("Usage: /export [ID], or /export all [file]"); return; }
      // Keep the spaces inside the path.
      dispatchIntent({ type: "workbookExportRequested", path: raw.trim().replace(/^\/*\S+\s+\S+\s*/, "") || undefined });
      return;
    }

    if (lower === "view" || lower === "edit" || lower === "delete" || lower === "export") {
      const entry = commandEntry(lower, args[0]);
      if (!entry) return;
      if (lower === "delete" || lower === "export") dispatchIntent({ type: "commandSubmitted", raw: `/${lower} ${entry.id}` });
      else openEntry(entry, lower === "edit", true);
      return;
    }

    if (lower === "test") {
      if (args.length === 1 && args[0].toLowerCase() === "pictures") {
        const problem = pictureProblem();
        if (problem) showError(problem);
        else if (!entries.some((entry) => pictureFor(workbook, entry))) showError("No word of this workbook has a picture yet.");
        else onStartPractice("pictures");
        return;
      }
      if (args.length > 1 || (args[0] && (!/^\d+$/.test(args[0]) || Number(args[0]) <= 0))) { showError("Usage: /test [count], or /test pictures"); return; }
      onStartPractice(args[0] ? Number(args[0]) : undefined);
      return;
    }

    if (lower === "list") {
      dispatchIntent({ type: "commandSubmitted", raw });
      return;
    }

    if (lower === "search") {
      setBuffer("");
      if (args.length === 0) dispatchIntent({ type: "inputFocusChanged", focus: "search" });
      else { dispatchIntent({ type: "inputFocusChanged", focus: "command" }); changeSearch(args.join(" ")); }
      return;
    }

    if (lower === "menu") {
      onBackToMenu();
      return;
    }

    if (lower === "add") {
      onAddEntry();
      return;
    }

    if (lower === "import") {
      if (args.length > 0 && args.join(" ").toLowerCase() !== "paste") {
        // Keep the spaces inside the path.
        const path = raw.trim().replace(/^\/*\S+\s+/, "");
        dispatchIntent({ type: "importPathLoadRequested", path, alternate: true });
        return;
      }
      dispatchIntent({ type: "commandSubmitted", raw: args.length ? "/import paste" : "/import" });
      return;
    }

    if (lower === "exit") {
      onQuit();
      return;
    }

    showError(`Unknown command: /${command}`);
  }

  const isDeleteKey = useDeleteKeyCheck();
  const canSwitchScope = mode.kind === "command" && !hasCommandText && otherWorkbooks.length > 0 && (activeSearchQuery !== "" || inputFocus === "search");

  useInput((input, key) => {
    if (key.ctrl && input === "c") {
      onQuit();
      return;
    }

    if (orchestrationRef.current.message && (mode.kind === "command" || mode.kind === "importPath")) dispatchIntent({ type: "messageShown", message: null });

    if (mode.kind === "delete") {
      if (!key.ctrl && !key.meta && input.toLowerCase() === "y") dispatchIntent({ type: "deleteConfirmed" });
      else if (key.escape || input.toLowerCase() === "n") cancelActiveMode();
      return;
    }
    if (mode.kind === "listOrder") {
      if (mode.saving) return;
      if (key.escape) cancelActiveMode();
      else if (key.upArrow || key.downArrow) dispatchIntent({ type: "listOrderMoved", delta: key.upArrow ? -1 : 1 });
      else if (key.return) dispatchIntent({ type: "listOrderConfirmed" });
      return;
    }
    if (mode.kind === "help") {
      if (key.escape || key.return) cancelActiveMode();
      else if (key.upArrow || key.downArrow) setHelpOffset(Math.max(0, Math.min(maxHelpOffset, safeHelpOffset + (key.upArrow ? -1 : 1))));
      return;
    }
    if (mode.kind === "importPreview" || mode.kind === "importText") return; // The import screens handle their own keys.

    if (key.escape) {
      if (mode.kind !== "command") {
        cancelActiveMode();
      } else if (hasCommandText) {
        setBuffer("");
      } else if (inputFocus === "search" && !searchDraft) {
        if (searchOthers) dispatchIntent({ type: "searchScopeSwitched" });
        dispatchIntent({ type: "inputFocusChanged", focus: "command" });
      } else if (searchDraft) {
        clearSearch();
      } else {
        onBackToMenu();
      }
      return;
    }

    if (mode.kind === "importPath" && key.ctrl && input === "u") {
      setBuffer("");
      return;
    }

    if (mode.kind === "importLoading") return;

    // Fast typing can deliver "/del" as one chunk, so keep everything after the slash too.
    if (mode.kind === "command" && inputFocus === "table" && !key.ctrl && !key.meta && /^\/[^\x00-\x1f\x7f]*$/.test(input)) {
      dispatchIntent({ type: "selectedCommandStarted", buffer: input });
      return;
    }

    if (mode.kind === "command" && inputFocus === "table" && key.ctrl && (input === "t" || input === "r")) {
      changeSelectedMark(input === "t" ? toggleStar : toggleReviewSoon);
      return;
    }

    if (mode.kind === "command" && inputFocus === "table" && key.delete && isDeleteKey()) {
      if (selectedEntryId !== null) dispatchIntent({ type: "commandSubmitted", raw: `/delete ${selectedEntryId}` });
      return;
    }

    if (mode.kind === "command" && (key.upArrow || key.downArrow) && !commandPaletteActive) {
      dispatchIntent({ type: "listFocusMoved", delta: key.upArrow ? -1 : 1 });
      return;
    }

    if (key.upArrow && commandPaletteActive) {
      setSuggestionIndex((current) => (current <= 0 ? commandSuggestions.length - 1 : current - 1));
      return;
    }

    if (key.downArrow && commandPaletteActive) {
      setSuggestionIndex((current) => (current >= commandSuggestions.length - 1 ? 0 : current + 1));
      return;
    }

    if ((key.leftArrow || key.rightArrow) && textInputActive && buffer.length > 0) {
      return;
    }

    if ((key.leftArrow || key.rightArrow) && mode.kind === "command" && inputFocus === "search" && searchDraft.length > 0) {
      return;
    }

    if (key.leftArrow && mode.kind === "command" && !commandPaletteActive) {
      dispatchIntent({ type: "pageChanged", delta: -1 });
      return;
    }

    if (key.rightArrow && mode.kind === "command" && !commandPaletteActive) {
      dispatchIntent({ type: "pageChanged", delta: 1 });
      return;
    }

    if (key.leftArrow || key.rightArrow || key.backspace || key.delete) {
      return;
    }

    if (key.tab) {
      if (commandPaletteActive && commandSuggestions.length > 0) autocompleteHighlightedCommand();
      else if (canSwitchScope) dispatchIntent({ type: "searchScopeSwitched" });
      return;
    }

    if (key.return) {
      const current = buffer;
      if (mode.kind === "command" && inputFocus === "table") {
        const selected = findListedEntry(orchestrationRef.current, selectedEntryId);
        if (selected) openEntry(selected);
      } else if (mode.kind === "command" && inputFocus === "search") {
        // The first match, so a search ends on a word.
        if (visibleEntries.length > 0) syncOrchestration({ ...orchestrationRef.current, inputFocus: "table", selectedEntryId: visibleEntries[safePageIndex * pageSize].id });
      } else if (commandPaletteActive && commandSuggestions.length > 0) {
        submitHighlightedCommand();
      } else if (mode.kind === "command") {
        submitCommand(current);
      } else if (mode.kind === "importPath") {
        dispatchIntent({ type: "importPathLoadRequested", path: current, alternate: mode.alternate });
      }
      return;
    }

  });

  const pageCount = getPageCount(visibleEntries.length, pageSize);
  const safePageIndex = clampPageIndex(pageIndex, visibleEntries.length, pageSize);
  const pageText = `← Page ${safePageIndex + 1}/${pageCount} →`;
  const workbookNames = useMemo(() => listsOthers ? new Map([workbook, ...otherWorkbooks].map(({ id, name }) => [id, name])) : undefined, [listsOthers, workbook, otherWorkbooks]);
  const tableLayout = useMemo(() => buildTableLayout(entries, workbook.metadataAttributes, tagTypes, width, workbookNames), [entries, workbook.metadataAttributes, tagTypes, width, workbookNames]);
  const listedTagTypes = useMemo(() => listsOthers && otherWords ? [...tagTypes, ...otherWords.tagTypes] : tagTypes, [listsOthers, otherWords, tagTypes]);
  const searchedCount = entries.length + (listsOthers ? otherWords?.entries.length ?? 0 : 0);
  const scopeNote = otherWords || !activeSearchQuery ? otherMatchesNote({ query: activeSearchQuery, ...matches, otherWorkbooks, searchOthers }) : "";
  const highlightedId = mode.kind === "delete" ? mode.entryId : mode.kind === "command" && (inputFocus === "table" || commandForSelected) ? selectedEntryId : null;
  const pageEntries = visibleEntries.slice(safePageIndex * pageSize, (safePageIndex + 1) * pageSize);
  // When a panel covers part of the page, keep the word that a command will act on in view.
  const firstRow = Math.max(0, pageEntries.findIndex((entry) => entry.id === highlightedId) - layout.tableRows + 1);
  const shownEntries = pageEntries.slice(firstRow, firstRow + layout.tableRows);
  const noMatches = Boolean(activeSearchQuery) && visibleEntries.length === 0 && layout.tableRows > 0;
  // Blank rows keep the inputs in place while a search or the last page shows fewer words.
  const blankRows = Math.max(0, Math.min(layout.tableRows, searchedCount) - (noMatches ? 1 : shownEntries.length));
  const wordCount = `${entries.length} ${entries.length === 1 ? "word" : "words"}`;
  const listSummary = `${wordCount} · ${listOrderSummary(orchestration.workbook.listOrder)}`;
  const matchCount = `${visibleEntries.length} of ${searchedCount} ${visibleEntries.length === 1 ? "matches" : "match"}`;
  // Sized for the whole list, so the box keeps its width while results and pages change.
  const lastPage = getPageCount(entries.length, pageSize);
  const listInfoWidth = displayWidth(`${listSummary} · ← Page ${lastPage}/${lastPage} →`);
  const searchBoxWidth = Math.min(SEARCH_BOX_WIDTH, Math.max(MIN_SEARCH_BOX_WIDTH, width - listInfoWidth - 2), Math.max(12, width - displayWidth(pageText) - 2));
  const detailWidth = width - searchBoxWidth - displayWidth(` · ${pageText}`) - 2;
  const listDetail = (activeSearchQuery ? [`${matchCount} “${activeSearchQuery}”`, matchCount] : [listSummary, wordCount]).find((text) => displayWidth(text) <= detailWidth);
  const pageInfo = listDetail ? ` · ${pageText}` : pageText;
  const searchFocused = mode.kind === "command" && inputFocus === "search";
  const searchInputWidth = searchBoxWidth - 4;
  const searchPlaceholder = (searchOthers ? WIDE_SEARCH_PLACEHOLDERS : SEARCH_PLACEHOLDERS).find((text) => displayWidth(text) + 2 <= searchInputWidth) ?? "";
  const promptColor = mode.kind !== "command" || inputFocus === "command" ? SELECTED_TEXT_COLOR : TABLE_LINE_COLOR;
  const keyHints = buildKeyHints({
    mode, inputFocus, paletteActive: commandPaletteActive, hasCommandText, searchDraft, searching: Boolean(activeSearchQuery), hasResults: visibleEntries.length > 0,
    scopeSwitch: !canSwitchScope ? null : searchOthers ? "leave" : !activeSearchQuery || matches.others.length > 0 ? "add" : null,
    selectedEntry: inputFocus === "table" ? visibleEntries.find((entry) => entry.id === selectedEntryId) : undefined,
  });
  const messageRows = messageLines.map((line, index) => <Text key={`message-${index}`} color={message ? MESSAGE_COLORS[message.tone] : undefined}>{padLine(line, width)}</Text>);

  if (mode.kind === "help") {
    return <Box flexDirection="column">
      <PageTitle text={`Help - ${workbook.name}`} width={width} />
      <Text>{padLine("", width)}</Text>
      {helpLines.slice(safeHelpOffset, safeHelpOffset + helpRows).map((line) => <Text key={line}>{padLine(line, width)}</Text>)}
      <HintBar hints={maxHelpOffset > 0 ? ["↑↓ scroll", "Esc close"] : ["Esc close"]} width={width} />
    </Box>;
  }

  if (mode.kind === "importText") return <ImportTextScreen mode={mode} text={orchestration.importDraft} entries={entries} tagTypes={tagTypes} savedWords={orchestration.savedWords} workbook={orchestration.workbook} width={width} rows={rows} dispatch={dispatchIntent} />;
  if (mode.kind === "importPreview") return <ImportScreen mode={mode} workbook={orchestration.workbook} width={width} rows={rows} dispatch={dispatchIntent} />;

  return (
    <Box flexDirection="column">
      <ScreenHeader workbook={workbook} showProgress={workbookProgressEnabled} width={width} />
      <VocabularyTableBorder layout={tableLayout} position="top" />
      <VocabularyTableHeader layout={tableLayout} />
      <VocabularyTableBorder layout={tableLayout} position="middle" />
      {shownEntries.map((entry) => <VocabularyTableRow key={entry.id} workbookId={workbook.id} entry={entry} layout={tableLayout} tagTypes={listedTagTypes} query={activeSearchQuery} selected={entry.id === highlightedId}
        tierColors={tierColorsEnabled} tierSelection={tierSelectionEnabled} showStar={listStarsEnabled} showReviewMark={listReviewMarksEnabled} />)}
      {noMatches ? <Text color={AUXILIARY_TEXT_COLOR}>{padLine(`  No word matches “${activeSearchQuery}”.`, width)}</Text> : null}
      <VocabularyTableBorder layout={tableLayout} position="bottom" />
      {Array.from({ length: blankRows }, (_, index) => <Text key={`blank-${index}`}>{padLine("", width)}</Text>)}
      <Box width={width} alignItems="center">
        <Box width={searchBoxWidth} borderStyle="single" borderColor={searchFocused ? SELECTED_TEXT_COLOR : TABLE_LINE_COLOR} paddingX={1}>
          <CaretInputLine prefix="⌕ " placeholder={searchPlaceholder} value={searchDraft} onChange={changeSearch} width={searchInputWidth} color="white" focus={searchFocused} inputKey="workbook-search" />
        </Box>
        <Text color={activeSearchQuery ? ACCENT_COLOR : AUXILIARY_TEXT_COLOR}>{rightLine(listDetail ?? "", width - searchBoxWidth - displayWidth(pageInfo))}</Text>
        <Text color={AUXILIARY_TEXT_COLOR}>{pageInfo}</Text>
      </Box>
      {layout.messageReplacesHints ? null : messageRows.length ? messageRows : <Text color={matches.others.length ? ACCENT_COLOR : AUXILIARY_TEXT_COLOR}>{padLine(scopeNote && `  ${scopeNote}`, width)}</Text>}
      <Text color={promptColor}>{"─".repeat(width)}</Text>
      <CaretInputLine key={textInputKey} prefix="> " value={buffer} onChange={setBuffer} width={width} focus={textInputActive} inputKey={textInputKey} />
      <Text color={promptColor}>{"─".repeat(width)}</Text>
      {mode.kind === "listOrder" ? <>
        <Text bold color={SELECTED_TEXT_COLOR}>{padLine("Select a list order", width)}</Text>
        {LIST_ORDER_OPTIONS.map((option, index) => <ChoiceRow key={option.value} text={option.label} selected={index === mode.choice} width={width} color="white" />)}
      </> : null}
      {commandPaletteActive
        ? suggestionLines.map((line, index) => {
          const hasCommands = commandSuggestions.length > 0;
          const isActive = hasCommands && index + commandSuggestionScrollOffset === commandSuggestionIndex;
          return (
            <Text key={`suggestion-${index}-${line.commandText}-${line.hintText}`} backgroundColor={isActive ? SELECTED_ROW_COLOR : undefined}>
              <Text bold={hasCommands} color={!hasCommands ? AUXILIARY_TEXT_COLOR : isActive ? SELECTED_TEXT_COLOR : "white"}>
                {hasCommands ? (isActive ? "> " : "  ") : ""}
                {line.commandText}
              </Text>
              <Text color={isActive ? "white" : AUXILIARY_TEXT_COLOR}>
                {" "}
                {line.hintText}
              </Text>
            </Text>
          );
        })
        : null}
      {layout.messageReplacesHints && messageRows.length ? messageRows : <HintBar hints={keyHints} width={width} />}
    </Box>
  );
}
