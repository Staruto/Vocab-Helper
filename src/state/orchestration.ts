import { localCalendarDay } from "../domain/calendar.js";
import type { PracticeSessionResult, EntryRow, EntryUpdateOptions, ImportEntryInput, ImportResult, TagType, WorkbookRow } from "../data/db.js";
import { cleanImportPath, parseLabeledTextImport, type ImportPreview } from "../domain/import.js";
import { createEmptyFilePreview, createImportPreview, includedImportRows, updateImportPreview, type ImportPreviewIntent, type ImportPreviewMode, type ImportTextMode } from "./import-preview.js";
import { LIST_ORDER_OPTIONS, LIST_ORDER_USAGE, parseListOrder, type ListOrder } from "../domain/list-order.js";
import { filterEntriesForSearch } from "../domain/search.js";
import { changeListPage, moveListFocus, restoreListPosition, VOCABULARY_PAGE_SIZE, type VocabularyListFocus } from "./list-navigation.js";
import { createPracticeSessionState, updatePracticeSession, type PracticeSessionIntent, type PracticeSessionState } from "./practice-session.js";

export type ParameterizedCommand = "edit" | "delete";

export type UiMode =
  | { kind: "command" }
  | { kind: "listOrder"; choice: number; saving?: boolean; error?: string }
  | { kind: "commandArg"; command: ParameterizedCommand }
  | { kind: "delete"; entryId: number; label: string }
  | { kind: "help" }
  | { kind: "importPath"; alternate: boolean }
  | { kind: "importLoading"; path: string; alternate: boolean; requestId?: number; previous?: ImportPreviewMode }
  | ImportTextMode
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
  /** Typed or pasted records that have not been imported yet. */
  importDraft: string;
  importError?: string;
  practice: PracticeState;
};

export type OrchestrationCapabilities = {
  list: { saveOrder(workbookId: number, order: ListOrder): WorkbookRow };
  reads: { listEntries(workbookId: number): EntryRow[]; getEntry(entryId: number): EntryRow | null; listTagTypes(workbookId: number): TagType[]; getWorkbook(workbookId: number): WorkbookRow | null };
  writes: { addEntry(workbookId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[]): EntryRow; updateEntry(entryId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[], options?: EntryUpdateOptions): EntryRow; deleteEntry(entryId: number): void };
  import: { readLabeledTextFile(path: string): Promise<{ path: string; text: string }>; importEntries(workbookId: number, entries: ImportEntryInput[], options?: EntryUpdateOptions): ImportResult; readWorkbookImportPath(workbookId: number): string | null; saveWorkbookImportPath(workbookId: number, path: string | null): WorkbookRow };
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
  | { type: "practiceCandidatesRequested"; workbookId: number; count: number }
  | { type: "practiceStarted"; candidates: EntryRow[]; requestId?: number }
  | { type: "practiceCandidatesFailed"; requestId: number; error: string }
  | { type: "practiceCancelled" }
  | { type: "practiceMeaningCycled" }
  | { type: "practiceAnswerChanged"; answer: string }
  | { type: "practiceAnswerSubmitted"; answer: string }
  | { type: "practiceAnswerRetried" }
  | { type: "practiceRetryAdvanced" }
  | { type: "practiceStarToggled" }
  | { type: "practiceReviewSoonToggled" }
  | { type: "practiceDetailRequested" }
  | { type: "practiceDetailContinued" }
  | { type: "practiceSaveRetried" }
  | { type: "practiceSessionSaved"; requestId: number; entries: EntryRow[] }
  | { type: "practiceSaveFailed"; requestId: number; error: string };

export type Effect =
  | { type: "saveListOrder"; workbookId: number; order: ListOrder }
  | { type: "loadEntries"; workbookId: number; message?: string }
  | { type: "loadPracticeCandidates"; workbookId: number; count: number; requestId: number }
  | { type: "loadImportPreview"; workbookId: number; path: string; requestId: number }
  | { type: "commitImport"; workbookId: number; path: string; entries: ImportEntryInput[]; options: EntryUpdateOptions; remember: boolean }
  | { type: "deleteEntry"; entryId: number }
  | { type: "completePracticeSession"; requestId: number; workbookId: number; results: PracticeSessionResult[]; completedDay: string };

export type Transition = { state: OrchestrationState; effects: Effect[] };

const status = (message: string, count = 5): string[] => [...message.split("\n").slice(-count), ...Array(Math.max(0, count - message.split("\n").length)).fill("")];
const normalize = (raw: string): string[] => raw.trim().replace(/^\/+/, "").split(/\s+/).filter(Boolean);
const entryLabel = (entry: EntryRow) => `#${entry.id} ${entry.vocabulary}`;

export function createInitialState(workbook: WorkbookRow, entries: EntryRow[] = [], tagTypes: TagType[] = [], pageSize = VOCABULARY_PAGE_SIZE): OrchestrationState {
  return { workbook, entries, tagTypes, activeSearchQuery: "", pageIndex: 0, pageSize, selectedEntryId: entries[0]?.id ?? null, commandBuffer: "", inputFocus: "command", statusLines: status("Ready."), mode: { kind: "command" }, importRequestId: 0, importDraft: "", practice: { ...createPracticeSessionState(), requestId: 0 } };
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
  if (state.mode.kind === "importPreview" && state.mode.pending === "saving" && intent.type !== "importCommitFailed" && intent.type !== "importCommitted") return { state, effects: [] };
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
    if (lower === "import") {
      const saved = state.workbook.importFilePath;
      return update(state, args[0]?.toLowerCase() === "paste" || state.workbook.importDefaults.source === "paste" || !saved ? { type: "importTextOpened" } : { type: "importPathLoadRequested", path: saved, alternate: false });
    }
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
  if (intent.type === "importPathLoadRequested") {
    const path = cleanImportPath(intent.path);
    const preview = state.mode.kind === "importPreview" ? state.mode : null;
    if (!path) return { state: { ...state, mode: preview ? { ...preview, error: "A file path is required." } : state.mode, statusLines: status("A file path is required.") }, effects: [] };
    const requestId = state.importRequestId + 1;
    // An open preview stays on screen while a file loads, and survives a failed load.
    const mode: UiMode = preview ? { ...preview, pending: "loading", error: undefined } : { kind: "importLoading", path, alternate: Boolean(intent.alternate), requestId, previous: state.mode.kind === "importText" ? state.mode.previous : undefined };
    return { state: { ...state, importRequestId: requestId, mode, statusLines: status("Reading and validating import file...") }, effects: [{ type: "loadImportPreview", workbookId: state.workbook.id, path, requestId }] };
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
    return { state: { ...state, mode: createImportPreview({ path: "", pasted: true, preview, existing: state.entries }, state, state.mode.previous), statusLines: status("Import preview ready.") }, effects: [] };
  }
  if (intent.type === "importReloadRequested") return state.mode.kind === "importPreview" && !state.mode.pasted && state.mode.path && !state.mode.pending ? update(state, { type: "importPathLoadRequested", path: state.mode.path }) : { state, effects: [] };
  if (intent.type === "importPreviewLoaded") {
    if (intent.requestId !== state.importRequestId) return { state, effects: [] };
    const { path, preview, existing } = intent;
    return { state: { ...state, mode: createImportPreview({ path, preview, existing }, state, state.mode.kind === "importPreview" ? state.mode : state.mode.kind === "importLoading" ? state.mode.previous : undefined), statusLines: status("Import preview ready.") }, effects: [] };
  }
  if (intent.type === "importLoadFailed") {
    if (intent.requestId !== state.importRequestId) return { state, effects: [] };
    const message = `Could not load '${intent.path}': ${intent.error}`;
    if (state.mode.kind === "importPreview") return { state: { ...state, mode: { ...state.mode, pending: undefined, error: message }, statusLines: status(message) }, effects: [] };
    return { state: { ...state, mode: { kind: "importPath", alternate: true }, commandBuffer: intent.path, statusLines: status(message), importError: intent.error }, effects: [] };
  }
  if (intent.type === "importCommitFailed") return state.mode.kind === "importPreview"
    ? { state: { ...state, mode: { ...state.mode, pending: undefined, error: intent.error }, statusLines: status(intent.error) }, effects: [] } : { state, effects: [] };
  if (intent.type === "importConfirmed") {
    const mode = state.mode;
    if (mode.kind !== "importPreview" || mode.pending) return { state, effects: [] };
    const fail = (error: string): Transition => ({ state: { ...state, mode: { ...mode, error } }, effects: [] });
    if (mode.pathBuffer !== mode.path) return fail("Press Enter to load this file before importing.");
    const included = includedImportRows(mode);
    if (!included.length) return fail("There is nothing to import.");
    return {
      state: { ...state, mode: { ...mode, pending: "saving", error: undefined }, statusLines: status("Importing entries...") },
      effects: [{ type: "commitImport", workbookId: state.workbook.id, path: mode.path, entries: included.map((row) => row.record.entry!), options: { preserveTestData: mode.preserveTestData }, remember: mode.remember }],
    };
  }
  if (intent.type === "importCommitted") return {
    state: { ...state, workbook: { ...state.workbook, importFilePath: intent.importFilePath }, mode: { kind: "command" }, commandBuffer: "", statusLines: status(intent.message),
      importDraft: state.mode.kind === "importPreview" && state.mode.pasted ? "" : state.importDraft },
    effects: [{ type: "loadEntries", workbookId: state.workbook.id, message: intent.message }],
  };
  if (intent.type.startsWith("import")) return state.mode.kind === "importPreview"
    ? { state: { ...state, mode: updateImportPreview(state.mode, intent as ImportPreviewIntent, state) }, effects: [] } : { state, effects: [] };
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
  if (intent.type === "practiceStarToggled") {
    return applyPracticeSession(state, { type: "starToggled" });
  }

  if (intent.type === "practiceReviewSoonToggled") {
    return applyPracticeSession(state, { type: "reviewSoonToggled" });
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

