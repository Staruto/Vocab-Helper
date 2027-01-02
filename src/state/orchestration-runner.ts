import type { PracticeSessionResult, EntryRow, EntryUpdateOptions, ImportResult, WorkbookRow } from "../data/db.js";
import { exportEntryText, exportWorkbookText } from "../domain/entry-text.js";
import { saveExportFile } from "../domain/export-file.js";
import { loadLabeledTextFile, parseLabeledTextImport } from "../domain/import.js";
import type { ListOrder } from "../domain/list-order.js";
import type { OtherWords } from "../domain/other-words.js";
import type { Question, TestSettings } from "../domain/questions.js";
import { Clipboard } from "./clipboard.js";
import type { Effect, Intent, OrchestrationCapabilities, OrchestrationState } from "./orchestration.js";

function importResultMessage(result: ImportResult, state: OrchestrationState): string {
  const rows = state.mode.kind === "importPreview" ? state.mode.rows : [];
  const skipped = rows.filter((row) => row.status === "skipped").length;
  const leftOut = rows.filter((row) => row.excluded).length;
  return [`Added ${result.added}, updated ${result.updated}, unchanged ${result.unchanged}`, skipped ? `, skipped ${skipped}` : "", leftOut ? `, left out ${leftOut}` : "", "."].join("");
}

export async function executeEffect(effect: Effect, state: OrchestrationState, capabilities: OrchestrationCapabilities): Promise<Intent> {
  switch (effect.type) {
    case "saveListOrder":
      try {
        const workbook = capabilities.list.saveOrder(effect.workbookId, effect.order);
        return { type: "listOrderSaved", workbook, entries: capabilities.reads.listEntries(effect.workbookId) };
      } catch (error) {
        return { type: "listOrderFailed", error: error instanceof Error ? error.message : "Could not save or reload list order." };
      }
    case "loadEntries":
      return { type: "entriesLoaded", entries: capabilities.reads.listEntries(effect.workbookId), message: effect.message };
    case "loadOtherWords":
      return { type: "otherWordsLoaded", words: capabilities.reads.listOtherWords(effect.workbookId) };
    case "loadPracticeQuestions":
      try {
        return { type: "practiceStarted", requestId: effect.requestId, questions: capabilities.practice.selectPracticeQuestions(effect.workbookId, effect.settings) };
      } catch (error) {
        return { type: "practiceQuestionsFailed", requestId: effect.requestId, error: error instanceof Error ? error.message : "Could not load practice entries." };
      }
    case "loadImportPreview": {
      try {
        const source = await capabilities.import.readLabeledTextFile(effect.path);
        const preview = parseLabeledTextImport(source.text, state.workbook, state.tagTypes);
        return { type: "importPreviewLoaded", requestId: effect.requestId, path: source.path, preview, existing: capabilities.reads.listEntries(effect.workbookId) };
      } catch (error) {
        return { type: "importLoadFailed", requestId: effect.requestId, path: effect.path, error: error instanceof Error ? error.message : "Could not read the import file." };
      }
    }
    case "commitImport": {
      let result;
      try {
        result = capabilities.import.importEntries(effect.workbookId, effect.entries, effect.options);
      } catch (error) {
        return { type: "importCommitFailed", error: error instanceof Error ? error.message : "Import failed; no entries were written." };
      }
      const lines = [importResultMessage(result, state)];
      let importFilePath = state.workbook.importFilePath;
      if (effect.remember) {
        // The entries are already saved, so a failure here must not look like a failed import.
        try {
          importFilePath = capabilities.import.saveWorkbookImportPath(effect.workbookId, effect.path).importFilePath;
          lines.push(state.workbook.importDefaults.source === "paste" ? "This is now the default import file." : "/import now opens this file first.");
        } catch (error) { lines.push(`Could not remember the file: ${error instanceof Error ? error.message : "unknown error"}`); }
      }
      return { type: "importCommitted", message: lines.join("\n"), importFilePath };
    }
    case "deleteEntry":
      capabilities.writes.deleteEntry(effect.entryId);
      return { type: "entriesLoaded", entries: state.entries.filter((entry) => entry.id !== effect.entryId), message: "Entry deleted." };
    case "exportEntry": {
      // Read again, because the list shows a word of another workbook under the fields of the open one.
      const entry = capabilities.reads.getEntry(effect.entryId);
      const workbook = entry && capabilities.reads.getWorkbook(entry.workbookId);
      if (!workbook) return { type: "exportFinished", message: { text: `Entry #${effect.entryId} was not found.`, tone: "error" } };
      try {
        await capabilities.clipboard.write(exportEntryText(entry, { workbook, tagTypes: capabilities.reads.listTagTypes(workbook.id) }));
        return { type: "exportFinished", message: { text: `${entry.vocabulary} copied. Paste it into /add, /import paste, or another app.`, tone: "info" } };
      } catch (error) {
        return { type: "exportFinished", message: { text: `Could not copy ${entry.vocabulary}: ${error instanceof Error ? error.message : "unknown error"}`, tone: "error" } };
      }
    }
    case "exportWorkbook": {
      try {
        const workbook = capabilities.reads.getWorkbook(effect.workbookId)!;
        // In the order they were added, whatever the list shows, so that an import adds them in that order again.
        const entries = capabilities.reads.listEntries(workbook.id).sort((left, right) => left.id - right.id);
        const path = await capabilities.export.saveFile(exportWorkbookText(entries, { workbook, tagTypes: capabilities.reads.listTagTypes(workbook.id) }), workbook.name, effect.path);
        return { type: "exportFinished", message: { text: `${entries.length} ${entries.length === 1 ? "word" : "words"} saved to ${path}`, tone: "info" } };
      } catch (error) {
        return { type: "exportFinished", message: { text: `Could not export the workbook: ${error instanceof Error ? error.message : "unknown error"}`, tone: "error" }, retry: effect.path && `/export all ${effect.path}` };
      }
    }
    case "completePracticeSession": {
      try {
        const entries = capabilities.practice.completePracticeSession(effect.workbookId, effect.results, effect.completedDay);
        return { type: "practiceSessionSaved", requestId: effect.requestId, entries };
      } catch (error) {
        return { type: "practiceSaveFailed", requestId: effect.requestId, error: error instanceof Error ? error.message : "Could not save practice results." };
      }
    }
  }
}

export function createOrchestrationCapabilities(backend: {
  setWorkbookListOrder(workbookId: number, order: ListOrder): WorkbookRow;
  listEntries(workbookId: number): EntryRow[]; getEntry(entryId: number): EntryRow | null; listTagTypes(workbookId: number): import("../data/db.js").TagType[]; getWorkbook(workbookId: number): WorkbookRow | null; listOtherWorkbooks(workbookId: number): WorkbookRow[]; listOtherWords(workbookId: number): OtherWords;
  addEntry(workbookId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[]): EntryRow; updateEntry(entryId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[], options?: EntryUpdateOptions): EntryRow; deleteEntry(entryId: number): void;
  importEntries(workbookId: number, entries: import("../data/db.js").ImportEntryInput[], options?: import("../data/db.js").ImportOptions): import("../data/db.js").ImportResult; setWorkbookImportFilePath(workbookId: number, path: string | null): WorkbookRow; selectPracticeQuestions(workbookId: number, settings: TestSettings): Question[]; completePracticeSession(workbookId: number, results: PracticeSessionResult[], completedDay: string): EntryRow[];
}): OrchestrationCapabilities {
  const clipboard = new Clipboard();
  return { clipboard: { write: (text) => clipboard.write(text) }, export: { saveFile: saveExportFile }, list: { saveOrder: (id, order) => backend.setWorkbookListOrder(id, order) }, reads: { listEntries: (id) => backend.listEntries(id), getEntry: (id) => backend.getEntry(id), listTagTypes: (id) => backend.listTagTypes(id), getWorkbook: (id) => backend.getWorkbook(id), listOtherWorkbooks: (id) => backend.listOtherWorkbooks(id), listOtherWords: (id) => backend.listOtherWords(id) }, writes: { addEntry: (...args) => backend.addEntry(...args), updateEntry: (...args) => backend.updateEntry(...args), deleteEntry: (id) => backend.deleteEntry(id) }, import: { readLabeledTextFile: loadLabeledTextFile, importEntries: (id, entries, options) => backend.importEntries(id, entries, options), readWorkbookImportPath: (id) => backend.getWorkbook(id)?.importFilePath ?? null, saveWorkbookImportPath: (id, path) => backend.setWorkbookImportFilePath(id, path) }, practice: { selectPracticeQuestions: (id, settings) => backend.selectPracticeQuestions(id, settings), completePracticeSession: (id, results, day) => backend.completePracticeSession(id, results, day) } };
}
