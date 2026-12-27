import { localCalendarDay } from "../domain/calendar.js";
import type { PracticeSessionResult, EntryRow, EntryUpdateOptions, ImportEntryInput, ImportResult, TagType, WorkbookRow } from "../data/db.js";
import type { ImportPreview, ImportPreviewFilter, ImportDiagnostic } from "../domain/import.js";
import { IMPORT_EXIT_CHOICES } from "../domain/import.js";
import { LIST_ORDER_OPTIONS, LIST_ORDER_USAGE, parseListOrder, type ListOrder } from "../domain/list-order.js";
import { filterEntriesForSearch } from "../domain/search.js";
import { changeListPage, moveListFocus, restoreListPosition, VOCABULARY_PAGE_SIZE, type VocabularyListFocus } from "./list-navigation.js";
import { createPracticeSessionState, updatePracticeSession, type PracticeSessionIntent, type PracticeSessionState } from "./practice-session.js";

export type { ImportPreview, ImportPreviewFilter, ImportDiagnostic };
export type ImportPreviewFocus = "path" | "filters" | "records";
export type ParameterizedCommand = "edit" | "delete";
export type ImportPreviewMode = { kind: "importPreview"; path: string; pathBuffer: string; preview: ImportPreview; pageIndex: number; filter: ImportPreviewFilter; focus: ImportPreviewFocus; loading?: boolean; error?: string };

export type UiMode =
  | { kind: "command" }
  | { kind: "listOrder"; choice: number; saving?: boolean; error?: string }
  | { kind: "commandArg"; command: ParameterizedCommand }
  | { kind: "delete"; entryId: number; label: string }
  | { kind: "help" }
  | { kind: "importPath"; alternate: boolean }
  | { kind: "importLoading"; path: string; alternate: boolean; requestId?: number }
  | { kind: "importSaveDefault"; path: string; save: boolean; resultMessage: string }
  | { kind: "importPending"; phase: "checking" | "saving"; previous: ImportPreviewMode }
  | { kind: "importConfirm"; previous: ImportPreviewMode; updated: number; choice: number }
  | ImportPreviewMode;

export type PracticePhase = "loading" | PracticeSessionState["phase"];
export type PracticeState = Omit<PracticeSessionState, "phase"> & { phase: PracticePhase; requestId: number };

export type OrchestrationState = {
  workbook: WorkbookRow;
  entries: EntryRow[];
  tagTypes: TagType[];
  activeSearchQuery: string;
  pageIndex: number;
  pageSize: number;
  selectedEntryId: number | null;
  commandBuffer: string;
  inputFocus: VocabularyListFocus;
  statusLines: string[];
  mode: UiMode;
  importRequestId: number;
  importError?: string;
  practice: PracticeState;
};

export type OrchestrationCapabilities = {
  list: { saveOrder(workbookId: number, order: ListOrder): WorkbookRow };
  reads: { listEntries(workbookId: number): EntryRow[]; getEntry(entryId: number): EntryRow | null; listTagTypes(workbookId: number): TagType[]; getWorkbook(workbookId: number): WorkbookRow | null };
  writes: { addEntry(workbookId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[]): EntryRow; updateEntry(entryId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[], options?: EntryUpdateOptions): EntryRow; deleteEntry(entryId: number): void };
  import: { readLabeledTextFile(path: string): Promise<{ path: string; text: string }>; previewImportUpdates(workbookId: number, entries: ImportEntryInput[]): number; importEntries(workbookId: number, entries: ImportEntryInput[], options?: EntryUpdateOptions): ImportResult; readWorkbookImportPath(workbookId: number): string | null; saveWorkbookImportPath(workbookId: number, path: string | null): WorkbookRow };
  practice: { selectPracticeCandidates(workbookId: number, count: number): EntryRow[]; completePracticeSession(workbookId: number, results: PracticeSessionResult[], completedDay: string): EntryRow[] };
};

export type Intent =
  | { type: "listOrderMoved"; delta: number }
  | { type: "listOrderConfirmed" }
  | { type: "listOrderSaved"; workbook: WorkbookRow; entries: EntryRow[] }
  | { type: "listOrderFailed"; error: string }
  | { type: "modeCancelled"; message?: string }
  | { type: "inputFocusChanged"; focus: VocabularyListFocus }
  | { type: "listFocusMoved"; delta: -1 | 1 }
  | { type: "commandSubmitted"; raw: string }
  | { type: "searchChanged"; query: string }
  | { type: "pageChanged"; delta: number }
  | { type: "pageSizeChanged"; pageSize: number }
  | { type: "deleteConfirmationSubmitted"; value: string }
  | { type: "importPathLoadRequested"; path: string; alternate?: boolean }
  | { type: "importReloadRequested" }
  | { type: "importPreviewFilterChanged"; filter: ImportPreviewFilter }
  | { type: "importPreviewPageChanged"; delta: number }
  | { type: "importPathBufferChanged"; path: string }
  | { type: "importConfirmed" }
  | { type: "importUpdatesChecked"; updated: number }
  | { type: "importChoiceMoved"; delta: number }
  | { type: "importChoiceConfirmed" }
  | { type: "importPreviewReturned" }
  | { type: "importSavePathDecision"; save: boolean }
  | { type: "importSavePathToggled" }
  | { type: "importPreviewFocusChanged"; focus: ImportPreviewFocus }
  | { type: "entriesLoaded"; entries: EntryRow[]; message?: string }
  | { type: "importPreviewLoaded"; requestId: number; path: string; preview: ImportPreview }
  | { type: "importLoadFailed"; requestId: number; path: string; error: string }
  | { type: "importCommitFailed"; error: string }
  | { type: "importCommitted"; result: ImportResult; resultMessage: string; path: string }
  | { type: "importPathSaved"; path: string | null }
  | { type: "practiceCandidatesRequested"; workbookId: number; count: number }
  | { type: "practiceStarted"; candidates: EntryRow[]; requestId?: number }
  | { type: "practiceCandidatesFailed"; requestId: number; error: string }
  | { type: "practiceCancelled" }
  | { type: "practiceMeaningCycled" }
  | { type: "practiceAnswerChanged"; answer: string }
  | { type: "practiceAnswerSubmitted"; answer: string }
  | { type: "practiceAnswerRetried" }
  | { type: "practiceRetryAdvanced" }
  | { type: "practiceDetailRequested" }
  | { type: "practiceDetailContinued" }
  | { type: "practiceSaveRetried" }
  | { type: "practiceSessionSaved"; requestId: number; entries: EntryRow[] }
  | { type: "practiceSaveFailed"; requestId: number; error: string };

export type Effect =
  | { type: "saveListOrder"; workbookId: number; order: ListOrder }
  | { type: "loadEntries"; workbookId: number }
  | { type: "loadPracticeCandidates"; workbookId: number; count: number; requestId: number }
  | { type: "loadImportPreview"; workbookId: number; path: string; requestId: number }
  | { type: "checkImportUpdates"; workbookId: number; entries: ImportEntryInput[] }
  | { type: "commitImport"; workbookId: number; path: string; entries: ImportEntryInput[]; options: EntryUpdateOptions }
  | { type: "saveImportPath"; workbookId: number; path: string | null }
  | { type: "deleteEntry"; entryId: number }
  | { type: "completePracticeSession"; requestId: number; workbookId: number; results: PracticeSessionResult[]; completedDay: string };

export type Transition = { state: OrchestrationState; effects: Effect[] };

const status = (message: string, count = 5): string[] => [...message.split("\n").slice(-count), ...Array(Math.max(0, count - message.split("\n").length)).fill("")];
const normalize = (raw: string): string[] => raw.trim().replace(/^\/+/, "").split(/\s+/).filter(Boolean);
const entryLabel = (entry: EntryRow) => `#${entry.id} ${entry.vocabulary}`;

export function createInitialState(workbook: WorkbookRow, entries: EntryRow[] = [], tagTypes: TagType[] = [], pageSize = VOCABULARY_PAGE_SIZE): OrchestrationState {
  return { workbook, entries, tagTypes, activeSearchQuery: "", pageIndex: 0, pageSize, selectedEntryId: entries[0]?.id ?? null, commandBuffer: "", inputFocus: "command", statusLines: status("Ready."), mode: { kind: "command" }, importRequestId: 0, practice: { ...createPracticeSessionState(), requestId: 0 } };
}

function visibleListEntries(state: OrchestrationState): EntryRow[] {
  return filterEntriesForSearch(state.entries, state.workbook, state.tagTypes, state.activeSearchQuery);
}

function sessionState(practice: PracticeState): PracticeSessionState {
  const { requestId: _requestId, ...session } = practice;
  return session as PracticeSessionState;
}

function applyPracticeSession(state: OrchestrationState, intent: PracticeSessionIntent): Transition {
  const practice = state.practice;
  const currentSession = sessionState(practice);
  const transition = updatePracticeSession(currentSession, intent, { completedDay: localCalendarDay() });
  const session = transition.state;
  let requestId = practice.requestId;
  let commandBuffer = state.commandBuffer;
  if (intent.type === "started" || intent.type === "cancelled") commandBuffer = "";
  if (intent.type === "answerRetried" && (practice.phase === "initial" || practice.phase === "retry") && practice.feedback === "Incorrect!") commandBuffer = "";
  if (intent.type === "detailContinued" && practice.phase === "detail") commandBuffer = "";
  if (intent.type === "retryAdvanced" && (practice.phase === "initial" || practice.phase === "retry") && practice.feedback === "Correct!") commandBuffer = "";
  if (intent.type === "saveRetried" && practice.phase === "saveFailed") commandBuffer = "";
  if (intent.type === "answerChanged" && (practice.phase === "initial" || practice.phase === "retry") && practice.feedback === null) commandBuffer = intent.answer;
  if (intent.type === "answerSubmitted" && (practice.phase === "initial" || practice.phase === "retry") && practice.feedback === null && practice.currentEntry) commandBuffer = intent.answer;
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

function commitImport(state: OrchestrationState, previous: ImportPreviewMode, preserveTestData: boolean): Transition {
  return {
    state: { ...state, mode: { kind: "importPending", phase: "saving", previous }, statusLines: status("Importing entries...") },
    effects: [{ type: "commitImport", workbookId: state.workbook.id, path: previous.path,
      entries: previous.preview.entries.map(({ recordNumber: _recordNumber, ...entry }) => entry), options: { preserveTestData } }],
  };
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
    const refreshed = { ...state, workbook: intent.workbook, entries: intent.entries };
    const position = restoreListPosition(visibleListEntries(refreshed), { pageIndex: 0, selectedEntryId: null, inputFocus: "command" }, state.pageSize);
    return { state: { ...refreshed, ...position, mode: { kind: "command" }, commandBuffer: "", statusLines: status(`List order saved: ${LIST_ORDER_OPTIONS.find((option) => option.value === intent.workbook.listOrder)!.label}. Loaded ${intent.entries.length} entries.`) }, effects: [] };
  }
  if (intent.type === "listOrderFailed") return { state: { ...state, mode: state.mode.kind === "listOrder" ? { ...state.mode, saving: false, error: intent.error } : state.mode, statusLines: status(intent.error) }, effects: [] };
  if (state.mode.kind === "importPending" && !["importUpdatesChecked", "importCommitFailed", "importCommitted"].includes(intent.type)) return { state, effects: [] };
  if (intent.type === "modeCancelled") return { state: { ...state, importRequestId: state.importRequestId + 1, mode: { kind: "command" }, commandBuffer: "", statusLines: status(intent.message ?? "Cancelled.") }, effects: [] };
  if (intent.type === "inputFocusChanged") return { state: { ...state, inputFocus: intent.focus }, effects: [] };
  if (intent.type === "listFocusMoved") return state.mode.kind === "command"
    ? { state: { ...state, ...moveListFocus(visibleListEntries(state), state, intent.delta, state.pageSize) }, effects: [] }
    : { state, effects: [] };
  if (intent.type === "practiceCandidatesRequested") {
    const requestId = state.practice.requestId + 1;
    return {
      state: { ...state, commandBuffer: "", practice: { ...createInitialState(state.workbook).practice, phase: "loading", requestId } },
      effects: [{ type: "loadPracticeCandidates", workbookId: intent.workbookId, count: intent.count, requestId }],
    };
  }
  if (intent.type === "entriesLoaded") {
    const refreshed = { ...state, entries: intent.entries };
    return { state: { ...refreshed, ...restoreListPosition(visibleListEntries(refreshed), state, state.pageSize), statusLines: status(intent.message ?? `Loaded ${intent.entries.length} entr${intent.entries.length === 1 ? "y" : "ies"}.`) }, effects: [] };
  }
  if (intent.type === "searchChanged") {
    const searched = { ...state, commandBuffer: "", activeSearchQuery: intent.query.trim() };
    return { state: { ...searched, ...restoreListPosition(visibleListEntries(searched), { ...state, pageIndex: 0, selectedEntryId: null }, state.pageSize), statusLines: status(intent.query.trim() ? "Search updated." : "Search cleared.") }, effects: [] };
  }
  if (intent.type === "pageChanged") return { state: { ...state, ...changeListPage(visibleListEntries(state), state, intent.delta, state.pageSize) }, effects: [] };
  if (intent.type === "commandSubmitted") {
    const [command, ...args] = normalize(intent.raw); const lower = command?.toLowerCase();
    if (lower === "list") {
      const order = parseListOrder(args);
      if (args.length > 0 && !order) return { state: { ...state, statusLines: status(LIST_ORDER_USAGE) }, effects: [] };
      const choice = LIST_ORDER_OPTIONS.findIndex((option) => option.value === (order ?? state.workbook.listOrder));
      const selection = { ...state, commandBuffer: "", inputFocus: "command" as const, mode: { kind: "listOrder" as const, choice } };
      return order ? update(selection, { type: "listOrderConfirmed" }) : { state: selection, effects: [] };
    }
    if (lower === "help") return { state: { ...state, mode: { kind: "help" }, commandBuffer: "" }, effects: [] };
    if (lower === "search") return update(state, { type: "searchChanged", query: args.join(" " ) });
    if (lower === "import") { const saved = state.workbook.importFilePath; return saved ? update(state, { type: "importPathLoadRequested", path: saved, alternate: false }) : { state: { ...state, mode: { kind: "importPath", alternate: true }, commandBuffer: "", statusLines: status("Enter the path to a UTF-8 .txt import file.") }, effects: [] }; }
    if (lower === "edit") return { state: { ...state, mode: { kind: "commandArg", command: "edit" }, commandBuffer: "/edit ", statusLines: status("Enter id for /edit.") }, effects: [] };
    if (lower === "delete") {
      const id = Number(args[0]);
      if (!args[0] || !Number.isInteger(id)) return { state: { ...state, mode: { kind: "commandArg", command: "delete" }, commandBuffer: "/delete ", statusLines: status("Enter id for /delete.") }, effects: [] };
      const entry = state.entries.find((item) => item.id === id);
      if (!entry) return { state: { ...state, statusLines: status(`Entry #${id} was not found.`) }, effects: [] };
      return { state: { ...state, mode: { kind: "delete", entryId: id, label: entryLabel(entry) }, commandBuffer: "", statusLines: status(`Type yes to delete ${entryLabel(entry)}.`) }, effects: [] };
    }
    return { state: { ...state, statusLines: status(command ? `Unknown command: ${command}` : "") }, effects: [] };
  }
  if (intent.type === "deleteConfirmationSubmitted") { if (state.mode.kind !== "delete") return { state, effects: [] }; if (intent.value.trim().toLowerCase() !== "yes") return { state: { ...state, mode: { kind: "command" }, commandBuffer: "", statusLines: status("Delete cancelled.") }, effects: [] }; return { state: { ...state, mode: { kind: "command" }, commandBuffer: "", statusLines: status("Deleting entry...") }, effects: [{ type: "deleteEntry", entryId: state.mode.entryId }, { type: "loadEntries", workbookId: state.workbook.id }] }; }
  if (intent.type === "importPathLoadRequested") { const requestId = state.importRequestId + 1; const path = intent.path.trim(); if (!path) return { state: { ...state, statusLines: status("A file path is required.") }, effects: [] }; return { state: { ...state, importRequestId: requestId, mode: { kind: "importLoading", path, alternate: Boolean(intent.alternate), requestId }, statusLines: status("Reading and validating import file...") }, effects: [{ type: "loadImportPreview", workbookId: state.workbook.id, path, requestId }] }; }
  if (intent.type === "importPreviewLoaded") { if (intent.requestId !== state.importRequestId) return { state, effects: [] }; return { state: { ...state, mode: { kind: "importPreview", path: intent.path, pathBuffer: intent.path, preview: intent.preview, pageIndex: 0, filter: "records", focus: "filters" }, statusLines: status("Import preview ready.") }, effects: [] }; }
  if (intent.type === "importLoadFailed") { if (intent.requestId !== state.importRequestId) return { state, effects: [] }; return { state: { ...state, mode: { kind: "importPath", alternate: true }, commandBuffer: intent.path, statusLines: status(`Could not load '${intent.path}': ${intent.error}`), importError: intent.error }, effects: [] }; }
  if (intent.type === "importCommitFailed") {
    const mode = state.mode;
    const previous = mode.kind === "importPending" ? mode.previous : mode.kind === "importPreview" ? mode : null;
    return previous ? { state: { ...state, mode: { ...previous, error: intent.error }, statusLines: status(intent.error) }, effects: [] } : { state, effects: [] };
  }
  if (intent.type === "importPathBufferChanged") { const mode = state.mode; return mode.kind === "importPreview" ? { state: { ...state, mode: { ...mode, pathBuffer: intent.path, error: undefined } }, effects: [] } : { state: { ...state, commandBuffer: intent.path }, effects: [] }; }
  if (intent.type === "importPreviewFilterChanged") { const mode = state.mode; return mode.kind === "importPreview" ? { state: { ...state, mode: { ...mode, filter: intent.filter, pageIndex: 0 } }, effects: [] } : { state, effects: [] }; }
  if (intent.type === "importSavePathToggled") { const mode = state.mode; return mode.kind === "importSaveDefault" ? { state: { ...state, mode: { ...mode, save: !mode.save } }, effects: [] } : { state, effects: [] }; }
  if (intent.type === "importPreviewFocusChanged") { const mode = state.mode; return mode.kind === "importPreview" ? { state: { ...state, mode: { ...mode, focus: intent.focus } }, effects: [] } : { state, effects: [] }; }
  if (intent.type === "importPreviewPageChanged") { const mode = state.mode; return mode.kind === "importPreview" ? { state: { ...state, mode: { ...mode, pageIndex: Math.max(0, mode.pageIndex + intent.delta) } }, effects: [] } : { state, effects: [] }; }
  if (intent.type === "importConfirmed") {
    const mode = state.mode;
    if (mode.kind !== "importPreview" || mode.preview.entries.length === 0) return { state, effects: [] };
    return { state: { ...state, mode: { kind: "importPending", phase: "checking", previous: { ...mode, error: undefined } } },
      effects: [{ type: "checkImportUpdates", workbookId: state.workbook.id, entries: mode.preview.entries.map(({ recordNumber: _recordNumber, ...entry }) => entry) }] };
  }
  if (intent.type === "importUpdatesChecked") {
    const mode = state.mode;
    if (mode.kind !== "importPending" || mode.phase !== "checking") return { state, effects: [] };
    return intent.updated > 0
      ? { state: { ...state, mode: { kind: "importConfirm", previous: mode.previous, updated: intent.updated, choice: 0 } }, effects: [] }
      : commitImport(state, mode.previous, true);
  }
  if (intent.type === "importPreviewReturned") return state.mode.kind === "importConfirm"
    ? { state: { ...state, mode: state.mode.previous }, effects: [] } : { state, effects: [] };
  if (intent.type === "importChoiceMoved") return state.mode.kind === "importConfirm"
    ? { state: { ...state, mode: { ...state.mode, choice: (state.mode.choice + intent.delta + IMPORT_EXIT_CHOICES.length) % IMPORT_EXIT_CHOICES.length } }, effects: [] } : { state, effects: [] };
  if (intent.type === "importChoiceConfirmed") {
    const mode = state.mode;
    if (mode.kind !== "importConfirm") return { state, effects: [] };
    if (mode.choice === 3) return update(state, { type: "importPreviewReturned" });
    if (mode.choice === 2) return update(state, { type: "modeCancelled", message: "Import discarded. No entries were written." });
    return commitImport(state, mode.previous, mode.choice === 0);
  }
  if (intent.type === "importCommitted") { const save = state.workbook.importFilePath !== intent.path; return { state: { ...state, mode: save ? { kind: "importSaveDefault", path: intent.path, save: false, resultMessage: intent.resultMessage } : { kind: "command" }, commandBuffer: "", statusLines: status(intent.resultMessage) }, effects: save ? [] : [{ type: "loadEntries", workbookId: state.workbook.id }] }; }
  if (intent.type === "importSavePathDecision") { const mode = state.mode; if (mode.kind !== "importSaveDefault") return { state, effects: [] }; return { state: { ...state, mode: { kind: "command" }, commandBuffer: "" }, effects: intent.save ? [{ type: "saveImportPath", workbookId: state.workbook.id, path: mode.path }, { type: "loadEntries", workbookId: state.workbook.id }] : [{ type: "loadEntries", workbookId: state.workbook.id }] }; }
  if (intent.type === "importPathSaved") return { state: { ...state, workbook: { ...state.workbook, importFilePath: intent.path }, statusLines: status("Import path saved.") }, effects: [] };
  if (intent.type === "practiceStarted") {
    const p = state.practice;
    if (intent.requestId !== undefined && (intent.requestId !== p.requestId || p.phase !== "loading")) return { state, effects: [] };
    return applyPracticeSession(state, { type: "started", candidates: intent.candidates });
  }
  if (intent.type === "practiceCandidatesFailed") {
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
  if (intent.type === "practiceDetailRequested") {
    return applyPracticeSession(state, { type: "detailRequested" });
  }
  if (intent.type === "practiceSaveRetried") {
    return applyPracticeSession(state, { type: "saveRetried" });
  }
  if (intent.type === "practiceSessionSaved" || intent.type === "practiceSaveFailed") {
    const p = state.practice;
    if (p.phase !== "saving" || intent.requestId !== p.requestId) return { state, effects: [] };
    return applyPracticeSession(state, intent.type === "practiceSaveFailed" ? { type: "saveFailed", error: intent.error } : { type: "saveSucceeded", entries: intent.entries });
  }
  if (intent.type === "practiceDetailContinued" || intent.type === "practiceRetryAdvanced") {
    return applyPracticeSession(state, { type: intent.type === "practiceDetailContinued" ? "detailContinued" : "retryAdvanced" });
  }
  return { state: next, effects };
}

