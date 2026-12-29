import React, { useEffect, useMemo, useRef, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { entryAttributeValue } from "../../domain/attributes.js";
import { WorkbookRow } from "../../data/db.js";
import { CaretInputLine } from "../components/text-input.js";
import { filterEntriesForSearch } from "../../domain/search.js";
import { LIST_ORDER_OPTIONS } from "../../domain/list-order.js";
import { restoreListPosition, type VocabularyListContext, type VocabularyListFocus } from "../../state/list-navigation.js";
import { buildWorkbookProgress } from "../display/workbook-display.js";
import { vocabularyScreenLayout } from "../display/vocabulary-layout.js";
import { UiMode } from "../../state/orchestration.js";
import { createInitialState, update as updateOrchestration } from "../../state/orchestration.js";
import { runTransitionEffects } from "../../state/ink-orchestration.js";
import { backend, orchestrationCapabilities } from "../services.js";
import { buildCommandSuggestions, getCommandPrefix, buildSuggestionLines, type ParameterizedCommand, normalizeCommand, buildHelpLines } from "../commands.js";
import { getPageCount, clampPageIndex, buildTableLayout, VocabularyTableCell } from "../components/vocabulary-table.js";
import { hintLines } from "../components/setting-rows.js";
import { markHints, toggleReviewSoon, toggleStar } from "../entry-marks.js";
import { TITLE } from "../title.js";
import { ImportScreen } from "./import-screen.js";
import { ImportTextScreen } from "./import-text-screen.js";
import { AUXILIARY_TEXT_COLOR, FOCUS_BAR_TEXT_COLOR, SELECTED_TEXT_COLOR, tierColor } from "../theme.js";
import { centerLine, displayWidth, padLine, rightLine } from "../text-layout.js";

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
  onViewEntry: (entryId: number, editing: boolean, listContext: VocabularyListContext) => void;
  onStartPractice: (count?: number) => void;
};

function buildStatusLines(message: string, lineCount = 5): string[] {
  const visible = message.split("\n").map((line) => line.trimEnd()).slice(-lineCount);
  while (visible.length < lineCount) {
    visible.push("");
  }
  return visible;
}

function idleStatus(activeSearchQuery: string): string {
  return `/ for commands, Esc ${activeSearchQuery ? "clears search" : "for menu"}.`;
}

function buildFooterHint(mode: UiMode, inputFocus: VocabularyListFocus, paletteActive: boolean, hasCommandText: boolean, searching: boolean, width: number): string {
  if (mode.kind === "listOrder") return "↑↓ select | Esc cancel";
  if (mode.kind === "importLoading") return "Esc cancel";
  if (mode.kind !== "command") return "Enter confirm | Esc cancel";
  if (paletteActive) return "↑↓ select | Esc close";
  if (hasCommandText) return "Enter run | Esc clear";
  if (inputFocus === "table") return "↑↓ rows | Enter view | ←/→ pages";
  const escape = searching ? "Esc clears" : "Esc menu";
  const full = `↑↓ rows/inputs | ←/→ pages | ${escape}`;
  return displayWidth(full) <= width ? full : `←/→ pages | ${escape}`;
}

export function VocabularyScreen({ workbook, initialListContext, importDraft, onBackToMenu, onQuit, onOpenSettings, onOpenTags, onOpenProfile, onAddEntry, onViewEntry, onStartPractice }: VocabularyScreenProps): JSX.Element {
  const { stdout } = useStdout();
  const [width, setWidth] = useState(() => stdout?.columns ?? 80);
  const [rows, setRows] = useState(() => stdout?.rows ?? 24);
  const [orchestration, setOrchestration] = useState(() => {
    const initial = createInitialState(backend.getWorkbook(workbook.id) ?? workbook, orchestrationCapabilities.reads.listEntries(workbook.id), orchestrationCapabilities.reads.listTagTypes(workbook.id), vocabularyScreenLayout(rows).pageSize);
    initial.importDraft = importDraft.current;
    initial.statusLines = buildStatusLines(idleStatus(initialListContext?.activeSearchQuery ?? ""));
    if (!initialListContext) return initial;
    const visible = filterEntriesForSearch(initial.entries, initial.workbook, initial.tagTypes, initialListContext.activeSearchQuery);
    return { ...initial, activeSearchQuery: initialListContext.activeSearchQuery, commandBuffer: initialListContext.commandBuffer, ...restoreListPosition(visible, initialListContext, initial.pageSize) };
  });
  const { entries, pageIndex, pageSize, mode, commandBuffer: buffer, activeSearchQuery, inputFocus, selectedEntryId, statusLines } = orchestration;
  const orchestrationRef = useRef(orchestration);
  const [searchDraft, setSearchDraft] = useState(initialListContext?.searchDraft ?? "");
  const [suggestionIndex, setSuggestionIndex] = useState(0);
  const [helpOffset, setHelpOffset] = useState(0);
  const [markMessage, setMarkMessage] = useState<{ entryId: number; text: string } | null>(null);
  const [tierColorsEnabled, setTierColorsEnabled] = useState(() => backend.getTierColorsEnabled());
  const [listStarsEnabled] = useState(() => backend.getListStarsEnabled());
  const [listReviewMarksEnabled] = useState(() => backend.getListReviewMarksEnabled());
  const [tierSelectionEnabled] = useState(() => backend.getTierSelectionEnabled());
  const [workbookProgressEnabled] = useState(() => backend.getWorkbookProgressEnabled());
  const tagTypes = orchestration.tagTypes;
  const visibleEntries = useMemo(() => filterEntriesForSearch(entries, workbook, tagTypes, activeSearchQuery), [entries, workbook, tagTypes, activeSearchQuery]);
  const textInputActive = (mode.kind === "command" && inputFocus === "command") || mode.kind === "commandArg" || mode.kind === "delete" || mode.kind === "importPath";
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
    syncOrchestration({ ...orchestrationRef.current, commandBuffer: value });
  }

  function setStatusLines(lines: string[]): void {
    syncOrchestration({ ...orchestrationRef.current, statusLines: lines });
  }

  function changeSelectedMark(toggle: typeof toggleStar): void {
    const current = orchestrationRef.current;
    const selected = current.entries.find((entry) => entry.id === current.selectedEntryId);
    if (!selected) return;
    const change = toggle(selected);
    syncOrchestration({ ...current, entries: current.entries.map((entry) => entry.id === selected.id ? change.entry : entry) });
    setMarkMessage({ entryId: selected.id, text: change.message });
  }

  function openEntry(entryId: number, editing = false, consumeCommand = false): void {
    const current = orchestrationRef.current;
    onViewEntry(entryId, editing, {
      activeSearchQuery: current.activeSearchQuery, searchDraft,
      commandBuffer: consumeCommand ? "" : current.commandBuffer,
      pageIndex: current.pageIndex, selectedEntryId: current.selectedEntryId, inputFocus: current.inputFocus,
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
  const layout = vocabularyScreenLayout(rows, commandPaletteActive ? "palette" : mode.kind === "listOrder" ? "listOrder" : "status");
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

  function applySearch(query: string): void {
    const normalized = query.trim();
    setSearchDraft(normalized);
    dispatchIntent({ type: "searchChanged", query: normalized });
  }

  function beginPendingCommand(command: ParameterizedCommand): void {
    dispatchIntent({ type: "commandSubmitted", raw: `/${command}` });
  }

  function cancelActiveMode(message = "Cancelled."): void {
    dispatchIntent({ type: "modeCancelled", message });
    setSuggestionIndex(0);
  }

  function submitHighlightedCommand(): void {
    const highlighted = commandSuggestions[commandSuggestionIndex];
    if (!highlighted) {
      return;
    }

    setBuffer("");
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
      if (args.length > 0) { setStatusLines(buildStatusLines("Usage: /profile")); return; }
      onOpenProfile();
      return;
    }
    if (lower === "help") {
      setHelpOffset(0);
      dispatchIntent({ type: "commandSubmitted", raw: "/help" });
      return;
    }

    if (lower === "view") {
      const entryId = Number(args[0]);
      if (!args[0] || !Number.isInteger(entryId)) { setStatusLines(buildStatusLines("Usage: /view <id>")); return; }
      const entry = orchestrationRef.current.entries.find((item) => item.id === entryId) ?? null;
      if (!entry || entry.workbookId !== workbook.id) { setStatusLines(buildStatusLines(`Entry #${entryId} was not found.`)); return; }
      openEntry(entry.id, false, true);
      return;
    }

    if (lower === "test") {
      if (args.length > 1 || (args[0] && (!/^\d+$/.test(args[0]) || Number(args[0]) <= 0))) { setStatusLines(buildStatusLines("Usage: /test [count]")); return; }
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
      else applySearch(args.join(" "));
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

    if (lower === "edit") {
      const entryId = Number(args[0]);
      if (!args[0] || Number.isNaN(entryId)) {
        beginPendingCommand("edit");
        return;
      }
      if (!Number.isInteger(entryId)) { setStatusLines(buildStatusLines("Usage: /edit <id>")); return; }
      const entry = orchestrationRef.current.entries.find((item) => item.id === entryId);
      if (!entry || entry.workbookId !== workbook.id) { setStatusLines(buildStatusLines(`Entry #${entryId} was not found.`)); return; }
      openEntry(entryId, true, true);
      return;
    }

    if (lower === "delete") {
      const entryId = Number(args[0]);
      if (!args[0] || Number.isNaN(entryId)) {
        beginPendingCommand("delete");
        return;
      }
      dispatchIntent({ type: "commandSubmitted", raw: `/delete ${entryId}` });
      return;
    }

    if (lower === "exit") {
      onQuit();
      return;
    }

    setStatusLines(buildStatusLines(`Unknown command: ${command}`));
  }

  function submitForm(value: string): void {
    const text = value.trim();
    if (mode.kind === "importPath") { dispatchIntent({ type: "importPathLoadRequested", path: value, alternate: mode.alternate }); return; }
    if (mode.kind === "importLoading") return;
    if (mode.kind === "delete") { dispatchIntent({ type: "deleteConfirmationSubmitted", value: text }); }
  }
  useInput((input, key) => {
    if (key.ctrl && input === "c") {
      onQuit();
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
      if (key.escape || key.return) cancelActiveMode(idleStatus(activeSearchQuery));
      else if (key.upArrow || key.downArrow) setHelpOffset(Math.max(0, Math.min(maxHelpOffset, safeHelpOffset + (key.upArrow ? -1 : 1))));
      return;
    }
    if (mode.kind === "importPreview" || mode.kind === "importText") return; // The import screens handle their own keys.

    if (key.escape) {
      if (mode.kind !== "command") {
        cancelActiveMode("Cancelled.");
      } else if (hasCommandText) {
        setBuffer("");
      } else if (activeSearchQuery) {
        applySearch("");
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
      syncOrchestration({ ...orchestrationRef.current, inputFocus: "command", commandBuffer: input });
      return;
    }

    if (mode.kind === "command" && inputFocus === "table" && key.ctrl && (input === "t" || input === "r")) {
      changeSelectedMark(input === "t" ? toggleStar : toggleReviewSoon);
      return;
    }
    setMarkMessage(null);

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
      if (commandPaletteActive && commandSuggestions.length > 0) {
        autocompleteHighlightedCommand();
      }
      return;
    }

    if (key.return) {
      const current = buffer;
      if (mode.kind === "command" && inputFocus === "table") {
        if (selectedEntryId !== null) openEntry(selectedEntryId);
      } else if (mode.kind === "command" && inputFocus === "search") {
        applySearch(searchDraft);
      } else if (commandPaletteActive && commandSuggestions.length > 0) {
        submitHighlightedCommand();
      } else if (mode.kind === "command" || mode.kind === "commandArg") {
        submitCommand(current);
      } else {
        submitForm(current);
      }
      return;
    }

  });

  const pageCount = getPageCount(visibleEntries.length, pageSize);
  const safePageIndex = clampPageIndex(pageIndex, visibleEntries.length, pageSize);
  const pageText = activeSearchQuery
    ? visibleEntries.length === 0 ? "0 matches" : `Page ${safePageIndex + 1}/${pageCount} | ${visibleEntries.length} matches`
    : `Page ${safePageIndex + 1}/${pageCount}`;
  const tableLayout = useMemo(
    () => buildTableLayout(visibleEntries, safePageIndex, width, pageSize, layout.tableRows, workbook.vocabularyLabel, workbook.meaningAttributes[0]?.label ?? "Primary Meaning", workbook.metadataAttributes),
    [visibleEntries, safePageIndex, width, pageSize, layout.tableRows, workbook.vocabularyLabel, workbook.meaningAttributes, workbook.metadataAttributes],
  );
  const screenTitle = `${TITLE} - ${workbook.name}`;
  const dailyProgress = buildWorkbookProgress(workbook);
  const searchBoxWidth = Math.min(34, Math.max(12, width - 56));
  const footerLeftWidth = Math.floor((width - searchBoxWidth) / 2);
  const footerRightWidth = Math.max(0, width - searchBoxWidth - footerLeftWidth);
  const footerHint = buildFooterHint(mode, inputFocus, commandPaletteActive, hasCommandText, Boolean(activeSearchQuery), footerRightWidth);
  // The idle hint describes Esc on an empty command line, so replace it while text is present.
  const idle = statusLines[0] === idleStatus(activeSearchQuery);
  const selectedEntry = mode.kind === "command" && inputFocus === "table" ? visibleEntries.find((entry) => entry.id === selectedEntryId) : undefined;
  const selectedHint = selectedEntry ? hintLines([...markHints(selectedEntry), idleStatus(activeSearchQuery)], width)[0] : "";
  const selectedMessage = markMessage && markMessage.entryId === selectedEntry?.id ? [markMessage.text] : idle ? [] : statusLines.filter(Boolean);
  const shownStatusLines = hasCommandText && idle ? buildStatusLines("Enter to run, Esc to clear.")
    : selectedEntry ? buildStatusLines([...selectedMessage, selectedHint].join("\n"))
    : statusLines;

  if (mode.kind === "help") {
    return <Box flexDirection="column">
      <Text color="cyan" bold>{centerLine(`Help - ${workbook.name}`, width)}</Text>
      <Text>{padLine("", width)}</Text>
      {helpLines.slice(safeHelpOffset, safeHelpOffset + helpRows).map((line) => <Text key={line}>{padLine(line, width)}</Text>)}
      <Text color={AUXILIARY_TEXT_COLOR}>{rightLine(maxHelpOffset > 0 ? "↑↓ scroll | Esc close" : "Esc close", width)}</Text>
    </Box>;
  }

  if (mode.kind === "importText") return <ImportTextScreen mode={mode} text={orchestration.importDraft} entries={entries} tagTypes={tagTypes} workbook={orchestration.workbook} width={width} rows={rows} dispatch={dispatchIntent} />;
  if (mode.kind === "importPreview") return <ImportScreen mode={mode} workbook={orchestration.workbook} width={width} rows={rows} dispatch={dispatchIntent} />;

  return (
    <Box flexDirection="column">
      <Text color="cyan" bold>
        {centerLine(screenTitle, width)}
      </Text>
      <Text wrap="truncate">{tableLayout.border}</Text>
      <Text wrap="truncate">{tableLayout.header}</Text>
      <Text wrap="truncate">{tableLayout.border}</Text>
      {tableLayout.entries.map((entry) => {
        const selected = mode.kind === "command" && inputFocus === "table" && entry.id === selectedEntryId;
        const colored = tierColorsEnabled && (!selected || tierSelectionEnabled);
        // ANSI inverse swaps these colors, so a selected row's text color becomes its bar.
        return <Text key={entry.id} wrap="truncate" inverse={selected} color={colored ? tierColor(entry) : undefined} backgroundColor={selected && colored ? FOCUS_BAR_TEXT_COLOR : undefined}>
          |{tableLayout.columns.map((column, index) => <React.Fragment key={column.key}>{column.key === "vocab" ? <VocabularyTableCell entry={entry} width={tableLayout.widths[index]} tagTypes={tagTypes} selected={selected} showStar={listStarsEnabled} showReviewMark={listReviewMarksEnabled} /> : padLine(entryAttributeValue(entry, column), tableLayout.widths[index])}|</React.Fragment>)}
        </Text>
      })}
      {activeSearchQuery && visibleEntries.length === 0 ? (
        <Text color={AUXILIARY_TEXT_COLOR}>|{padLine(`No vocabulary matches "${activeSearchQuery}".`, Math.max(1, tableLayout.border.length - 2))}|</Text>
      ) : null}
      <Text wrap="truncate">{tableLayout.border}</Text>
      {layout.showProgress ? <>
        <Text color={dailyProgress.color}>{centerLine(workbookProgressEnabled ? dailyProgress.label : "", width)}</Text>
        <Text color={dailyProgress.color}>{centerLine(workbookProgressEnabled ? dailyProgress.bar : "", width)}</Text>
      </> : null}
      <Box flexDirection="row" width={width} alignItems="center">
        <Box width={footerLeftWidth}><Text color={AUXILIARY_TEXT_COLOR}>{padLine(pageText, footerLeftWidth)}</Text></Box>
        <Box width={searchBoxWidth} borderStyle="single" borderColor={inputFocus === "search" ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR} paddingX={1}>
          <CaretInputLine prefix="⌕ Search: " value={searchDraft} onChange={setSearchDraft} width={Math.max(1, searchBoxWidth - 4)} color="white" focus={mode.kind === "command" && inputFocus === "search"} inputKey="workbook-search" />
        </Box>
        <Box width={footerRightWidth}><Text color={AUXILIARY_TEXT_COLOR} italic>{rightLine(footerHint, footerRightWidth)}</Text></Box>
      </Box>
      {layout.showProgress ? <Text>{padLine("", width)}</Text> : null}
      <Text color={inputFocus === "command" ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR}>{"─".repeat(width)}</Text>
      <CaretInputLine key={textInputKey} prefix="> " value={buffer} onChange={setBuffer} width={width} focus={textInputActive} inputKey={textInputKey} />
      <Text color={inputFocus === "command" ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR}>{"─".repeat(width)}</Text>
      {mode.kind === "listOrder" ? <>
        <Text bold color={SELECTED_TEXT_COLOR}>{padLine("Select a list order", width)}</Text>
        {layout.spaciousPanel ? <Text>{padLine("", width)}</Text> : null}
        {LIST_ORDER_OPTIONS.map((option, index) => <Text key={option.value} inverse={index === mode.choice} color={index === mode.choice ? undefined : "white"}>{padLine(`${index === mode.choice ? ">" : " "} ${option.label}`, width)}</Text>)}
        {layout.spaciousPanel ? <Text>{padLine("", width)}</Text> : null}
        <Text color={mode.error ? "red" : AUXILIARY_TEXT_COLOR} italic>{padLine(mode.error ?? (mode.saving ? "Saving list order..." : "↑↓ select | Enter apply | Esc cancel"), width)}</Text>
        {layout.spaciousPanel ? <Text>{padLine("", width)}</Text> : null}
      </> : null}
      {commandPaletteActive
        ? suggestionLines.map((line, index) => {
          const hasCommands = commandSuggestions.length > 0;
          const isActive = hasCommands && index + commandSuggestionScrollOffset === commandSuggestionIndex;
          return (
            <Text key={`suggestion-${index}-${line.commandText}-${line.hintText}`} inverse={isActive}>
              <Text bold={hasCommands} color={!hasCommands ? AUXILIARY_TEXT_COLOR : isActive ? undefined : "white"}>
                {hasCommands ? (isActive ? "> " : "  ") : ""}
                {line.commandText}
              </Text>
              <Text color={isActive ? undefined : AUXILIARY_TEXT_COLOR}>
                {" "}
                {line.hintText}
              </Text>
            </Text>
          );
        })
        : null}
      {commandPaletteActive && layout.spaciousPanel ? <Text>{padLine("", width)}</Text> : null}
      {!commandPaletteActive && mode.kind !== "listOrder"
        ? shownStatusLines.slice(0, layout.statusRows).map((line, index) => (
            <Text key={`status-${index}-${line}`} color={AUXILIARY_TEXT_COLOR}>
              {padLine(line, width)}
            </Text>
          ))
        : null}
    </Box>
  );
}
