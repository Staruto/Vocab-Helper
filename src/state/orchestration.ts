import { localCalendarDay } from "../domain/calendar.js";
import type { PracticeSessionResult, EntryRow, EntryUpdateOptions, ImportEntryInput, ImportOptions, ImportResult, TagType, WorkbookRow } from "../data/db.js";
import { cleanImportPath, parseLabeledTextImport, type ImportPreview } from "../domain/import.js";
import { createEmptyFilePreview, createImportPreview, includedImportRows, updateImportPreview, type ImportPreviewIntent, type ImportPreviewMode, type ImportTextMode } from "./import-preview.js";
import type { ListeningAnswer } from "../domain/listening.js";
import type { SavedWords } from "../domain/saved-words.js";
import { LIST_ORDER_OPTIONS, LIST_ORDER_USAGE, listOrderSummary, parseListOrder, type ListOrder } from "../domain/list-order.js";
import type { OtherWords } from "../domain/other-words.js";
import type { Question, TestSettings } from "../domain/questions.js";
import { filterEntriesForSearch } from "../domain/search.js";
import { changeListPage, moveListFocus, restoreListPosition, VOCABULARY_PAGE_SIZE, type VocabularyListFocus } from "./list-navigation.js";
import { createPracticeSessionState, updatePracticeSession, type PracticeSessionIntent, type PracticeSessionState } from "./practice-session.js";

export type UiMode =
  | { kind: "command" }
  | { kind: "listOrder"; choice: number; saving?: boolean; error?: string }
  | { kind: "delete"; entryId: number; vocabulary: string }
  | { kind: "help" }
  | { kind: "importPath"; alternate: boolean }
  | { kind: "importLoading"; path: string; alternate: boolean; requestId?: number; previous?: ImportPreviewMode }
  | ImportTextMode
  | ImportPreviewMode;

export type StatusMessage = { text: string; tone: "info" | "question" | "error" };

export type PracticePhase = "loading" | PracticeSessionState["phase"];
export type PracticeState = Omit<PracticeSessionState, "phase"> & { phase: PracticePhase; requestId: number };

export type OrchestrationState = {
  workbook: WorkbookRow;
  entries: EntryRow[];
  tagTypes: TagType[];
  /** What the workbooks of the same language already have. */
  savedWords: SavedWords;
  /** The other workbooks of the same language, and their words once a search needs them. */
  otherWorkbooks: WorkbookRow[];
  otherWords: OtherWords | null;
  activeSearchQuery: string;
  /** Searches list the matches of the other workbooks too, after those of this one. */
  searchOthers: boolean;
  pageIndex: number;
  pageSize: number;
  selectedEntryId: number | null;
  commandBuffer: string;
  inputFocus: VocabularyListFocus;
  /** The command being typed was started from the selected row, so it can leave out the word's ID. */
  commandForSelected: boolean;
  /** The result of the last action. The next key press clears it. */
  message: StatusMessage | null;
  mode: UiMode;
  importRequestId: number;
  /** Typed or pasted records that have not been imported yet. */
  importDraft: string;
  importError?: string;
  practice: PracticeState;
};

export type OrchestrationCapabilities = {
  list: { saveOrder(workbookId: number, order: ListOrder): WorkbookRow };
  reads: { listEntries(workbookId: number): EntryRow[]; getEntry(entryId: number): EntryRow | null; listTagTypes(workbookId: number): TagType[]; getWorkbook(workbookId: number): WorkbookRow | null; listOtherWorkbooks(workbookId: number): WorkbookRow[]; listOtherWords(workbookId: number): OtherWords };
  writes: { addEntry(workbookId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[]): EntryRow; updateEntry(entryId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[], options?: EntryUpdateOptions): EntryRow; deleteEntry(entryId: number): void };
  import: { readLabeledTextFile(path: string): Promise<{ path: string; text: string }>; importEntries(workbookId: number, entries: ImportEntryInput[], options?: ImportOptions): ImportResult; readWorkbookImportPath(workbookId: number): string | null; saveWorkbookImportPath(workbookId: number, path: string | null): WorkbookRow };
  clipboard: { write(text: string): Promise<void> };
  export: { /** Returns the path of the new file. */ saveFile(text: string, workbookName: string, path?: string): Promise<string> };
  practice: { selectPracticeQuestions(workbookId: number, settings: TestSettings): Question[]; completePracticeSession(workbookId: number, results: PracticeSessionResult[], completedDay: string): EntryRow[] };
};

export type Intent =
  | { type: "listOrderMoved"; delta: number }
  | { type: "listOrderConfirmed" }
  | { type: "listOrderSaved"; workbook: WorkbookRow; entries: EntryRow[] }
  | { type: "listOrderFailed"; error: string }
  | { type: "modeCancelled"; message?: string }
  | { type: "messageShown"; message: StatusMessage | null }
  | { type: "selectedCommandStarted"; buffer: string }
  | { type: "commandChanged"; buffer: string }
  | { type: "inputFocusChanged"; focus: VocabularyListFocus }
  | { type: "listFocusMoved"; delta: -1 | 1 }
  | { type: "commandSubmitted"; raw: string }
  | { type: "searchChanged"; query: string }
  | { type: "searchCleared" }
  | { type: "searchScopeSwitched" }
  | { type: "otherWordsLoaded"; words: OtherWords }
  | { type: "pageChanged"; delta: number }
  | { type: "pageSizeChanged"; pageSize: number }
  | { type: "deleteConfirmed" }
  | { type: "workbookExportRequested"; path?: string }
  | { type: "exportFinished"; message: StatusMessage; /** The command to correct, when its file could not be written. */ retry?: string }
  | { type: "importPathLoadRequested"; path: string; alternate?: boolean }
  | { type: "importReloadRequested" }
  | { type: "importTextOpened" }
  | { type: "importTextFocused"; focus: ImportTextMode["focus"] }
  | { type: "importDraftChanged"; text: string }
  | { type: "importDraftPreviewed" }
  | { type: "importSourceSwitched" }
  | { type: "importConfirmed" }
  | ImportPreviewIntent
  | { type: "entriesLoaded"; entries: EntryRow[]; message?: string }
  | { type: "importPreviewLoaded"; requestId: number; path: string; preview: ImportPreview; existing: EntryRow[] }
  | { type: "importLoadFailed"; requestId: number; path: string; error: string }
  | { type: "importCommitFailed"; error: string }
  | { type: "importCommitted"; message: string; importFilePath: string | null }
  | { type: "practiceQuestionsRequested"; workbookId: number; settings: TestSettings }
  | { type: "practiceStarted"; questions: Question[]; requestId?: number }
  | { type: "practiceQuestionsFailed"; requestId: number; error: string }
  | { type: "practiceCancelled" }
  | { type: "practiceMeaningCycled" }
  | { type: "practiceAnswerChanged"; answer: string }
  | { type: "practiceAnswerSubmitted"; answer: string }
  | { type: "practiceAnswerRetried" }
  | { type: "practiceAnswerRevealed" }
  | { type: "practiceWordHeard" }
  | { type: "practiceMeaningSelected"; answer: ListeningAnswer }
  | { type: "practiceMeaningChosen"; answer: ListeningAnswer }
  | { type: "practiceListeningSkipped" }
  | { type: "practiceStarToggled" }
  | { type: "practiceReviewSoonToggled" }
  | { type: "practiceDetailRequested" }
  | { type: "practiceDetailClosed" }
  | { type: "practiceContinued" }
  | { type: "practiceSaveRetried" }
  | { type: "practiceSessionSaved"; requestId: number; entries: EntryRow[] }
  | { type: "practiceSaveFailed"; requestId: number; error: string };

export type Effect =
  | { type: "saveListOrder"; workbookId: number; order: ListOrder }
  | { type: "loadEntries"; workbookId: number; message?: string }
  | { type: "loadOtherWords"; workbookId: number }
  | { type: "loadPracticeQuestions"; workbookId: number; settings: TestSettings; requestId: number }
  | { type: "loadImportPreview"; workbookId: number; path: string; requestId: number }
  | { type: "commitImport"; workbookId: number; path: string; entries: ImportEntryInput[]; options: ImportOptions; remember: boolean }
  | { type: "deleteEntry"; entryId: number }
  | { type: "exportEntry"; entryId: number }
  | { type: "exportWorkbook"; workbookId: number; path?: string }
  | { type: "completePracticeSession"; requestId: number; workbookId: number; results: PracticeSessionResult[]; completedDay: string };

export type Transition = { state: OrchestrationState; effects: Effect[] };

const info = (text: string): StatusMessage => ({ text, tone: "info" });
const failure = (text: string): StatusMessage => ({ text, tone: "error" });
const normalize = (raw: string): string[] => raw.trim().replace(/^\/+/, "").split(/\s+/).filter(Boolean);
/** Ends a command. One that was started from a row goes back to that row. */
const endCommand = (state: OrchestrationState) => ({ commandBuffer: "", commandForSelected: false, inputFocus: state.commandForSelected ? "table" as const : state.inputFocus });

export function createInitialState(workbook: WorkbookRow, entries: EntryRow[] = [], tagTypes: TagType[] = [], pageSize = VOCABULARY_PAGE_SIZE, savedWords: SavedWords = new Map(), otherWorkbooks: WorkbookRow[] = []): OrchestrationState {
  return { workbook, entries, tagTypes, savedWords, otherWorkbooks, otherWords: null, activeSearchQuery: "", searchOthers: false, pageIndex: 0, pageSize, selectedEntryId: entries[0]?.id ?? null, commandBuffer: "", inputFocus: "command", commandForSelected: false, message: null, mode: { kind: "command" }, importRequestId: 0, importDraft: "", practice: { ...createPracticeSessionState(), requestId: 0 } };
}

type SearchedState = Pick<OrchestrationState, "workbook" | "entries" | "tagTypes" | "otherWords" | "activeSearchQuery" | "searchOthers">;

/** The words that the search finds in this workbook, or all of them without a search, and those that it finds in the others. */
export function searchMatches({ workbook, entries, tagTypes, otherWords, activeSearchQuery }: Omit<SearchedState, "searchOthers">): { own: EntryRow[]; others: EntryRow[] } {
  return {
    own: filterEntriesForSearch(entries, workbook, tagTypes, activeSearchQuery),
    others: activeSearchQuery && otherWords ? filterEntriesForSearch(otherWords.entries, workbook, otherWords.tagTypes, activeSearchQuery) : [],
  };
}

export function visibleListEntries(state: SearchedState): EntryRow[] {
  const { own, others } = searchMatches(state);
  return state.searchOthers ? [...own, ...others] : own;
}

/** A word that the list can show, by its ID. */
export function findListedEntry({ entries, otherWords, searchOthers }: Pick<OrchestrationState, "entries" | "otherWords" | "searchOthers">, entryId: number | null): EntryRow | undefined {
  return entries.find(({ id }) => id === entryId) ?? (searchOthers ? otherWords?.entries.find(({ id }) => id === entryId) : undefined);
}

/** Words of other workbooks are read only when something is searched. */
function loadOtherWords({ workbook, otherWorkbooks, otherWords, activeSearchQuery }: OrchestrationState): Effect[] {
  return activeSearchQuery && otherWorkbooks.length && !otherWords ? [{ type: "loadOtherWords", workbookId: workbook.id }] : [];
}

function sessionState(practice: PracticeState): PracticeSessionState {
  const { requestId: _requestId, ...session } = practice;
  return session as PracticeSessionState;
}

function applyPracticeSession(state: OrchestrationState, intent: PracticeSessionIntent): Transition {
  const practice = state.practice;
  const currentSession = sessionState(practice);
  const transition = updatePracticeSession(currentSession, intent, { completedDay: localCalendarDay(), workbook: state.workbook });
  const session = transition.state;
  let requestId = practice.requestId;
  let commandBuffer = state.commandBuffer;
  if (session !== currentSession) {
    if (intent.type === "answerChanged" || intent.type === "answerSubmitted") commandBuffer = session.notCounted ? "" : intent.answer;
    else if (["started", "cancelled", "answerRetried", "continued", "saveRetried"].includes(intent.type)) commandBuffer = "";
  }
  if (session === currentSession && commandBuffer === state.commandBuffer && transition.effects.length === 0) return { state, effects: [] };
  if (transition.effects.length > 0) {
    requestId += 1;
    const effect = transition.effects[0];
    return {
      state: { ...state, commandBuffer: "", practice: { ...session, requestId } },
      effects: [{ type: "completePracticeSession", requestId, workbookId: state.workbook.id, results: effect.results, completedDay: effect.completedDay }],
    };
  }
  return { state: { ...state, commandBuffer, practice: { ...session, requestId } }, effects: [] };
}

export function update(state: OrchestrationState, intent: Intent): Transition {
  let next = state;
  const effects: Effect[] = [];
  if (intent.type === "pageSizeChanged") return { state: { ...state, pageSize: intent.pageSize, ...restoreListPosition(visibleListEntries(state), state, intent.pageSize) }, effects: [] };
  if (state.mode.kind === "listOrder" && state.mode.saving && intent.type !== "listOrderSaved" && intent.type !== "listOrderFailed") return { state, effects: [] };
  if (intent.type === "listOrderMoved") return state.mode.kind === "listOrder"
    ? { state: { ...state, mode: { kind: "listOrder", choice: (state.mode.choice + intent.delta + LIST_ORDER_OPTIONS.length) % LIST_ORDER_OPTIONS.length } }, effects: [] }
    : { state, effects: [] };
  if (intent.type === "listOrderConfirmed") {
    if (state.mode.kind !== "listOrder") return { state, effects: [] };
    return { state: { ...state, mode: { ...state.mode, saving: true, error: undefined } }, effects: [{ type: "saveListOrder", workbookId: state.workbook.id, order: LIST_ORDER_OPTIONS[state.mode.choice].value }] };
  }
  if (intent.type === "listOrderSaved") {
    const refreshed = { ...state, workbook: intent.workbook, entries: intent.entries, otherWords: null }; // The other words follow the new order too.
    const position = restoreListPosition(visibleListEntries(refreshed), { pageIndex: 0, selectedEntryId: null, inputFocus: "command" }, state.pageSize);
    return { state: { ...refreshed, ...position, mode: { kind: "command" }, commandBuffer: "", commandForSelected: false, message: info(`List order saved: ${listOrderSummary(intent.workbook.listOrder)}.`) }, effects: loadOtherWords(refreshed) };
  }
  if (intent.type === "listOrderFailed") return { state: { ...state, mode: state.mode.kind === "listOrder" ? { ...state.mode, saving: false, error: intent.error } : state.mode, message: failure(intent.error) }, effects: [] };
  if (state.mode.kind === "importPreview" && state.mode.pending === "saving" && intent.type !== "importCommitFailed" && intent.type !== "importCommitted") return { state, effects: [] };
  if (intent.type === "modeCancelled") return { state: { ...state, importRequestId: state.importRequestId + 1, mode: { kind: "command" }, ...endCommand(state), message: intent.message ? info(intent.message) : null }, effects: [] };
  if (intent.type === "messageShown") return { state: { ...state, message: intent.message }, effects: [] };
  if (intent.type === "selectedCommandStarted") return { state: { ...state, commandBuffer: intent.buffer, inputFocus: "command", commandForSelected: true }, effects: [] };
  if (intent.type === "commandChanged") return { state: { ...state, commandBuffer: intent.buffer, ...(intent.buffer || state.mode.kind !== "command" ? {} : endCommand(state)) }, effects: [] };
  if (intent.type === "inputFocusChanged") return { state: { ...state, inputFocus: intent.focus, commandForSelected: false }, effects: [] };
  if (intent.type === "listFocusMoved") return state.mode.kind === "command"
    ? { state: { ...state, commandForSelected: false, ...moveListFocus(visibleListEntries(state), state.commandForSelected ? { ...state, inputFocus: "table" } : state, intent.delta, state.pageSize) }, effects: [] }
    : { state, effects: [] };
  if (intent.type === "practiceQuestionsRequested") {
    const requestId = state.practice.requestId + 1;
    return {
      state: { ...state, commandBuffer: "", practice: { ...createInitialState(state.workbook).practice, phase: "loading", requestId } },
      effects: [{ type: "loadPracticeQuestions", workbookId: intent.workbookId, settings: intent.settings, requestId }],
    };
  }
  if (intent.type === "entriesLoaded") {
    const refreshed = { ...state, entries: intent.entries };
    return { state: { ...refreshed, ...restoreListPosition(visibleListEntries(refreshed), state, state.pageSize), message: intent.message ? info(intent.message) : null }, effects: [] };
  }
  if (intent.type === "searchChanged") {
    const searched = { ...state, commandForSelected: false, activeSearchQuery: intent.query.trim() };
    return { state: { ...searched, ...restoreListPosition(visibleListEntries(searched), { ...state, pageIndex: 0, selectedEntryId: null }, state.pageSize), message: null }, effects: loadOtherWords(searched) };
  }
  if (intent.type === "searchCleared") return update({ ...state, searchOthers: false }, { type: "searchChanged", query: "" });
  if (intent.type === "searchScopeSwitched" || intent.type === "otherWordsLoaded") {
    const searched = intent.type === "otherWordsLoaded" ? { ...state, otherWords: intent.words } : { ...state, searchOthers: !state.searchOthers };
    return { state: { ...searched, ...restoreListPosition(visibleListEntries(searched), state, state.pageSize) }, effects: [] };
  }
  if (intent.type === "pageChanged") return { state: { ...state, ...changeListPage(visibleListEntries(state), state, intent.delta, state.pageSize) }, effects: [] };
  if (intent.type === "commandSubmitted") {
    const [command, ...args] = normalize(intent.raw); const lower = command?.toLowerCase();
    if (lower === "list") {
      const order = parseListOrder(args);
      if (args.length > 0 && !order) return { state: { ...state, message: failure(LIST_ORDER_USAGE) }, effects: [] };
      const choice = LIST_ORDER_OPTIONS.findIndex((option) => option.value === (order ?? state.workbook.listOrder));
      const selection = { ...state, commandBuffer: "", inputFocus: "command" as const, mode: { kind: "listOrder" as const, choice } };
      return order ? update(selection, { type: "listOrderConfirmed" }) : { state: selection, effects: [] };
    }
    if (lower === "help") return { state: { ...state, mode: { kind: "help" } }, effects: [] };
    if (lower === "search") return update(state, { type: "searchChanged", query: args.join(" " ) });
    if (lower === "import") {
      const saved = state.workbook.importFilePath;
      return update(state, args[0]?.toLowerCase() === "paste" || state.workbook.importDefaults.source === "paste" || !saved ? { type: "importTextOpened" } : { type: "importPathLoadRequested", path: saved, alternate: false });
    }
    if (lower === "delete") {
      const entry = findListedEntry(state, Number(args[0]));
      if (!entry) return { state: { ...state, message: failure(`Entry #${args[0] ?? ""} was not found.`) }, effects: [] };
      const other = state.otherWorkbooks.find((workbook) => workbook.id === entry.workbookId);
      const question = other ? `Delete ${entry.vocabulary} and its test history from ${other.name}?` : `Delete #${entry.id} ${entry.vocabulary} and its test history?`;
      return { state: { ...state, mode: { kind: "delete", entryId: entry.id, vocabulary: entry.vocabulary }, commandBuffer: "", message: { text: question, tone: "question" } }, effects: [] };
    }
    if (lower === "export") {
      const entry = findListedEntry(state, Number(args[0]));
      if (!entry) return { state: { ...state, message: failure(`Entry #${args[0] ?? ""} was not found.`) }, effects: [] };
      return { state: { ...state, ...endCommand(state), message: info(`Copying ${entry.vocabulary}...`) }, effects: [{ type: "exportEntry", entryId: entry.id }] };
    }
    return { state: { ...state, message: command ? failure(`Unknown command: /${command}`) : null }, effects: [] };
  }
  if (intent.type === "workbookExportRequested") {
    if (!state.entries.length) return { state: { ...state, message: failure("This workbook has no words to export.") }, effects: [] };
    return { state: { ...state, ...endCommand(state), message: info(`Exporting ${state.workbook.name}...`) }, effects: [{ type: "exportWorkbook", workbookId: state.workbook.id, path: intent.path }] };
  }
  // An export takes a moment, so a question that was asked in the meantime stays.
  if (intent.type === "exportFinished") {
    if (state.mode.kind !== "command") return { state, effects: [] };
    const retry = intent.retry && !state.commandBuffer ? { commandBuffer: intent.retry, inputFocus: "command" as const } : {};
    return { state: { ...state, ...retry, message: intent.message }, effects: [] };
  }
  if (intent.type === "deleteConfirmed") {
    if (state.mode.kind !== "delete") return { state, effects: [] };
    const { entryId, vocabulary } = state.mode;
    const visible = visibleListEntries(state);
    const index = visible.findIndex((entry) => entry.id === entryId);
    // Deleting the selected word selects the one after it, or the one before it at the end of the list.
    const selectedEntryId = entryId === state.selectedEntryId ? (visible[index + 1] ?? visible[index - 1])?.id ?? null : state.selectedEntryId;
    return {
      state: {
        ...state, selectedEntryId, mode: { kind: "command" }, ...endCommand(state), message: null,
        otherWords: state.otherWords && { ...state.otherWords, entries: state.otherWords.entries.filter((entry) => entry.id !== entryId) },
      },
      effects: [{ type: "deleteEntry", entryId }, { type: "loadEntries", workbookId: state.workbook.id, message: `${vocabulary} deleted.` }],
    };
  }
  if (intent.type === "importPathLoadRequested") {
    const path = cleanImportPath(intent.path);
    const preview = state.mode.kind === "importPreview" ? state.mode : null;
    if (!path) return { state: { ...state, mode: preview ? { ...preview, error: "A file path is required." } : state.mode, message: failure("A file path is required.") }, effects: [] };
    const requestId = state.importRequestId + 1;
    // An open preview stays on screen while a file loads, and survives a failed load.
    const mode: UiMode = preview ? { ...preview, pending: "loading", error: undefined } : { kind: "importLoading", path, alternate: Boolean(intent.alternate), requestId, previous: state.mode.kind === "importText" ? state.mode.previous : undefined };
    return { state: { ...state, importRequestId: requestId, mode, message: info("Reading and validating import file...") }, effects: [{ type: "loadImportPreview", workbookId: state.workbook.id, path, requestId }] };
  }
  if (intent.type === "importTextOpened") {
    if (state.mode.kind === "importPreview" && state.mode.pending) return { state, effects: [] };
    const previous = state.mode.kind === "importPreview" ? state.mode : undefined;
    const line = previous?.pasted ? previous.preview.records.find((record) => record.recordNumber === previous.selected)?.line : undefined;
    return { state: { ...state, commandBuffer: "", mode: { kind: "importText", focus: "text", line: line === undefined ? undefined : line - 1, previous } }, effects: [] };
  }
  if (intent.type === "importSourceSwitched") {
    if (state.mode.kind === "importPreview") return update(state, { type: "importTextOpened" });
    if (state.mode.kind !== "importText") return { state, effects: [] };
    const { previous } = state.mode;
    if (previous && !previous.pasted) return { state: { ...state, mode: { ...previous, focus: "source", error: undefined } }, effects: [] };
    if (state.workbook.importFilePath) return update(state, { type: "importPathLoadRequested", path: state.workbook.importFilePath });
    return { state: { ...state, mode: createEmptyFilePreview(state.entries, state, previous) }, effects: [] };
  }
  if (intent.type === "importTextFocused") return state.mode.kind === "importText" ? { state: { ...state, mode: { ...state.mode, focus: intent.focus } }, effects: [] } : { state, effects: [] };
  if (intent.type === "importDraftChanged") return state.mode.kind === "importText" ? { state: { ...state, importDraft: intent.text, mode: { ...state.mode, error: undefined } }, effects: [] } : { state, effects: [] };
  if (intent.type === "importDraftPreviewed") {
    if (state.mode.kind !== "importText") return { state, effects: [] };
    const preview = parseLabeledTextImport(state.importDraft, state.workbook, state.tagTypes);
    if (!preview.records.length) return { state: { ...state, mode: { ...state.mode, error: "Type or paste at least one record first." } }, effects: [] };
    return { state: { ...state, mode: createImportPreview({ path: "", pasted: true, preview, existing: state.entries }, state, state.mode.previous), message: null }, effects: [] };
  }
  if (intent.type === "importReloadRequested") return state.mode.kind === "importPreview" && !state.mode.pasted && state.mode.path && !state.mode.pending ? update(state, { type: "importPathLoadRequested", path: state.mode.path }) : { state, effects: [] };
  if (intent.type === "importPreviewLoaded") {
    if (intent.requestId !== state.importRequestId) return { state, effects: [] };
    const { path, preview, existing } = intent;
    return { state: { ...state, mode: createImportPreview({ path, preview, existing }, state, state.mode.kind === "importPreview" ? state.mode : state.mode.kind === "importLoading" ? state.mode.previous : undefined), message: null }, effects: [] };
  }
  if (intent.type === "importLoadFailed") {
    if (intent.requestId !== state.importRequestId) return { state, effects: [] };
    const message = `Could not load '${intent.path}': ${intent.error}`;
    if (state.mode.kind === "importPreview") return { state: { ...state, mode: { ...state.mode, pending: undefined, error: message }, message: failure(message) }, effects: [] };
    return { state: { ...state, mode: { kind: "importPath", alternate: true }, commandBuffer: intent.path, message: failure(message), importError: intent.error }, effects: [] };
  }
  if (intent.type === "importCommitFailed") return state.mode.kind === "importPreview"
    ? { state: { ...state, mode: { ...state.mode, pending: undefined, error: intent.error }, message: failure(intent.error) }, effects: [] } : { state, effects: [] };
  if (intent.type === "importConfirmed") {
    const mode = state.mode;
    if (mode.kind !== "importPreview" || mode.pending) return { state, effects: [] };
    const fail = (error: string): Transition => ({ state: { ...state, mode: { ...mode, error } }, effects: [] });
    if (mode.pathBuffer !== mode.path) return fail("Press Enter to load this file before importing.");
    const included = includedImportRows(mode);
    if (!included.length) return fail("There is nothing to import.");
    return {
      state: { ...state, mode: { ...mode, pending: "saving", error: undefined }, message: null },
      effects: [{ type: "commitImport", workbookId: state.workbook.id, path: mode.path, entries: included.map((row) => row.record.entry!), options: { preserveTestData: mode.preserveTestData, leftOut: mode.rows.flatMap((row) => row.excluded && row.record.entry ? [row.record.entry] : []) }, remember: mode.remember }],
    };
  }
  if (intent.type === "importCommitted") return {
    state: { ...state, workbook: { ...state.workbook, importFilePath: intent.importFilePath }, mode: { kind: "command" }, ...endCommand(state), message: info(intent.message),
      importDraft: state.mode.kind === "importPreview" && state.mode.pasted ? "" : state.importDraft },
    effects: [{ type: "loadEntries", workbookId: state.workbook.id, message: intent.message }],
  };
  if (intent.type.startsWith("import")) return state.mode.kind === "importPreview"
    ? { state: { ...state, mode: updateImportPreview(state.mode, intent as ImportPreviewIntent, state) }, effects: [] } : { state, effects: [] };
  if (intent.type === "practiceStarted") {
    const p = state.practice;
    if (intent.requestId !== undefined && (intent.requestId !== p.requestId || p.phase !== "loading")) return { state, effects: [] };
    return applyPracticeSession(state, { type: "started", questions: intent.questions });
  }
  if (intent.type === "practiceQuestionsFailed") {
    const p = state.practice;
    if (intent.requestId !== p.requestId || p.phase !== "loading") return { state, effects: [] };
    return { state: { ...state, practice: { ...p, phase: "empty", error: intent.error } }, effects: [] };
  }
  if (intent.type === "practiceCancelled") {
    const transition = applyPracticeSession(state, { type: "cancelled" });
    return { state: { ...transition.state, practice: { ...transition.state.practice, requestId: state.practice.requestId + 1 } }, effects: transition.effects };
  }
  if (intent.type === "practiceMeaningCycled") {
    return applyPracticeSession(state, { type: "meaningCycled", meaningCount: state.workbook.meaningAttributes.length });
  }
  if (intent.type === "practiceAnswerChanged") {
    return applyPracticeSession(state, { type: "answerChanged", answer: intent.answer });
  }
  if (intent.type === "practiceAnswerSubmitted") {
    return applyPracticeSession(state, { type: "answerSubmitted", answer: intent.answer });
  }
  if (intent.type === "practiceAnswerRetried") {
    return applyPracticeSession(state, { type: "answerRetried" });
  }
  if (intent.type === "practiceAnswerRevealed") {
    return applyPracticeSession(state, { type: "answerRevealed" });
  }
  if (intent.type === "practiceWordHeard") {
    return applyPracticeSession(state, { type: "wordHeard" });
  }
  if (intent.type === "practiceMeaningSelected") {
    return applyPracticeSession(state, { type: "meaningSelected", answer: intent.answer });
  }
  if (intent.type === "practiceMeaningChosen") {
    return applyPracticeSession(state, { type: "meaningChosen", answer: intent.answer });
  }
  if (intent.type === "practiceListeningSkipped") {
    return applyPracticeSession(state, { type: "listeningSkipped" });
  }
  if (intent.type === "practiceStarToggled") {
    return applyPracticeSession(state, { type: "starToggled" });
  }

  if (intent.type === "practiceReviewSoonToggled") {
    return applyPracticeSession(state, { type: "reviewSoonToggled" });
  }
  if (intent.type === "practiceDetailRequested") {
    return applyPracticeSession(state, { type: "detailRequested" });
  }
  if (intent.type === "practiceDetailClosed") {
    return applyPracticeSession(state, { type: "detailClosed" });
  }
  if (intent.type === "practiceContinued") {
    return applyPracticeSession(state, { type: "continued" });
  }
  if (intent.type === "practiceSaveRetried") {
    return applyPracticeSession(state, { type: "saveRetried" });
  }
  if (intent.type === "practiceSessionSaved" || intent.type === "practiceSaveFailed") {
    const p = state.practice;
    if (p.phase !== "saving" || intent.requestId !== p.requestId) return { state, effects: [] };
    return applyPracticeSession(state, intent.type === "practiceSaveFailed" ? { type: "saveFailed", error: intent.error } : { type: "saveSucceeded", entries: intent.entries });
  }
  return { state: next, effects };
}

