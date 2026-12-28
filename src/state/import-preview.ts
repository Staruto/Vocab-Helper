import type { EntryRow, ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import { countChangedEntries, importFieldChanges, planImport, vocabularyKey, type ImportFieldChange, type ImportPlanItem, type ImportPlanStatus, type ImportTarget } from "../domain/import-plan.js";
import { importFilePathsEqual, type ImportPreview, type ImportRecord } from "../domain/import.js";

export const IMPORT_FILTERS = ["all", "new", "changed", "unchanged", "problems"] as const;
export type ImportFilter = typeof IMPORT_FILTERS[number];
export type ImportFocus = "source" | "path" | "remember" | "testData" | "filters" | "records";

export type ImportPreviewRow = {
  record: ImportRecord;
  status: ImportPlanStatus | "skipped";
  /** The user left this record out. Its status shows what including it would do. */
  excluded: boolean;
  changes: ImportFieldChange[];
  item?: ImportPlanItem;
  /** Line of the earlier record for the same word, whose values this one replaces. */
  repeatsLine?: number;
};

export type ImportPreviewMode = {
  kind: "importPreview";
  /** Whether the records come from the pasted text instead of a file. */
  pasted: boolean;
  /** Empty for pasted text, and until a file is chosen. */
  path: string;
  pathBuffer: string;
  preview: ImportPreview;
  existing: EntryRow[];
  rows: ImportPreviewRow[];
  excluded: number[];
  /** Record number of the selected row. */
  selected: number;
  filter: ImportFilter;
  focus: ImportFocus;
  detailOpen: boolean;
  preserveTestData: boolean;
  remember: boolean;
  pending?: "loading" | "saving";
  error?: string;
};

/** The editor for typed or pasted records. Its text is kept outside the mode, so that it survives leaving the screen. */
export type ImportTextMode = {
  kind: "importText";
  focus: "source" | "text";
  /** Line to start on, counted from zero. Without one, the caret starts at the end. */
  line?: number;
  /** The preview to go back to, or whose choices the next preview of the text keeps. */
  previous?: ImportPreviewMode;
  error?: string;
};

export type ImportPreviewIntent =
  | { type: "importPreviewMoved"; delta: -1 | 1 }
  | { type: "importPreviewPageChanged"; delta: -1 | 1; pageSize: number }
  | { type: "importPreviewFilterChanged"; filter: ImportFilter }
  | { type: "importPathBufferChanged"; path: string }
  | { type: "importRecordToggled" }
  | { type: "importTestDataToggled" }
  | { type: "importRememberToggled" }
  | { type: "importDetailToggled" };

type ImportContext = { workbook: WorkbookRow; tagTypes: TagType[] };

function buildRows(preview: ImportPreview, existing: EntryRow[], excluded: number[], { workbook, tagTypes }: ImportContext): ImportPreviewRow[] {
  const importable = preview.records.filter((record): record is ImportRecord & { entry: ImportEntryInput } => Boolean(record.entry));
  const plan = (records: typeof importable) => {
    const items = planImport(workbook, existing, records.map((record) => record.entry));
    return new Map(records.map((record, index) => [record.recordNumber, items[index]]));
  };
  // Leaving a record out can change what later records for the same word do.
  const included = plan(importable.filter((record) => !excluded.includes(record.recordNumber)));
  const everything = excluded.length ? plan(importable) : included;
  const lastLine = new Map<ImportTarget, number>();
  return preview.records.map((record): ImportPreviewRow => {
    const isExcluded = excluded.includes(record.recordNumber);
    const item = (isExcluded ? everything : included).get(record.recordNumber);
    if (!item) return { record, status: "skipped", excluded: false, changes: [] };
    const repeatsLine = isExcluded ? undefined : lastLine.get(item.target);
    if (!isExcluded) lastLine.set(item.target, record.line);
    return { record, status: item.status, excluded: isExcluded, item, repeatsLine, changes: importFieldChanges(item, workbook, tagTypes) };
  });
}

/** Identifies records across a reload, where editing the file can shift record numbers. */
function recordKeys(records: ImportRecord[]): Map<number, string> {
  const seen = new Map<string, number>();
  return new Map(records.map((record) => {
    const word = vocabularyKey(record.vocabulary);
    const occurrence = (seen.get(word) ?? 0) + 1;
    seen.set(word, occurrence);
    return [record.recordNumber, `${occurrence} ${word}`];
  }));
}

/** Opens the preview of a file or of pasted text. Reloading the same source keeps the choices already made. */
export function createImportPreview(source: { path: string; pasted?: boolean; preview: ImportPreview; existing: EntryRow[] }, context: ImportContext, previous?: ImportPreviewMode): ImportPreviewMode {
  const file = { ...source, pasted: source.pasted ?? false };
  const sameSource = previous && previous.pasted === file.pasted && (file.pasted || importFilePathsEqual(file.path, previous.path));
  const reloaded = sameSource ? previous : undefined;
  let excluded: number[] = [];
  if (reloaded) {
    const oldKeys = recordKeys(reloaded.preview.records);
    const keys = new Set(reloaded.excluded.map((number) => oldKeys.get(number)));
    const newKeys = recordKeys(file.preview.records);
    excluded = file.preview.records.filter((record) => record.entry && keys.has(newKeys.get(record.recordNumber))).map((record) => record.recordNumber);
  }
  const mode: ImportPreviewMode = {
    kind: "importPreview", ...file, pathBuffer: file.path, excluded, rows: buildRows(file.preview, file.existing, excluded, context),
    selected: reloaded?.selected ?? 1, filter: reloaded?.filter ?? "all",
    focus: reloaded && reloaded.focus !== "path" && reloaded.focus !== "source" ? reloaded.focus : "filters",
    detailOpen: false, preserveTestData: previous?.preserveTestData ?? context.workbook.importDefaults.preserveTestData, remember: reloaded?.remember ?? false,
  };
  const reachable = importFocusOrder(mode, context.workbook).includes(mode.focus) && (mode.focus !== "records" || visibleImportRows(mode).length > 0);
  return reachable ? mode : { ...mode, focus: "filters" };
}

/** The file side of the screen before any file is chosen. */
export function createEmptyFilePreview(existing: EntryRow[], context: ImportContext, previous?: ImportPreviewMode): ImportPreviewMode {
  return { ...createImportPreview({ path: "", preview: { records: [], entries: [], issues: [] }, existing }, context, previous), focus: "path" };
}

/** What importing the text would do right now, for the counts under the editor. */
export function countImportText(preview: ImportPreview, existing: EntryRow[], context: ImportContext): Record<ImportPreviewRow["status"], number> {
  const counts = { new: 0, changed: 0, unchanged: 0, skipped: 0 };
  for (const item of planImport(context.workbook, existing, preview.entries)) counts[item.status]++;
  counts.skipped = preview.records.length - preview.entries.length;
  return counts;
}

export function filterImportRows(rows: ImportPreviewRow[], filter: ImportFilter): ImportPreviewRow[] {
  if (filter === "all") return rows;
  if (filter === "problems") return rows.filter((row) => row.record.issues.length > 0);
  return rows.filter((row) => row.status === filter);
}

export function visibleImportRows(mode: Pick<ImportPreviewMode, "rows" | "filter">): ImportPreviewRow[] {
  return filterImportRows(mode.rows, mode.filter);
}

/** Position of the selected row, or of its nearest neighbor when the filter hides it. */
export function selectedImportIndex(mode: Pick<ImportPreviewMode, "selected">, rows: ImportPreviewRow[]): number {
  const index = rows.findIndex((row) => row.record.recordNumber >= mode.selected);
  return index < 0 ? rows.length - 1 : index;
}

export function includedImportRows(mode: Pick<ImportPreviewMode, "rows">): Array<ImportPreviewRow & { item: ImportPlanItem }> {
  return mode.rows.filter((row): row is ImportPreviewRow & { item: ImportPlanItem } => Boolean(row.item) && !row.excluded);
}

/** Number of saved words the import changes, which is what the test data choice applies to. */
export function changedWordCount(mode: Pick<ImportPreviewMode, "rows">): number {
  return countChangedEntries(includedImportRows(mode).map((row) => row.item));
}

export function canRememberImportPath(mode: Pick<ImportPreviewMode, "path">, workbook: WorkbookRow): boolean {
  return mode.path !== "" && !importFilePathsEqual(mode.path, workbook.importFilePath);
}

/** Focus stops from top to bottom, without the choices that have no effect. */
export function importFocusOrder(mode: Pick<ImportPreviewMode, "path" | "pasted" | "rows">, workbook: WorkbookRow): ImportFocus[] {
  return ["source", ...(mode.pasted ? [] : ["path" as const]), ...(canRememberImportPath(mode, workbook) ? ["remember" as const] : []), ...(changedWordCount(mode) > 0 ? ["testData" as const] : []), "filters", "records"];
}

export function updateImportPreview(current: ImportPreviewMode, intent: ImportPreviewIntent, context: ImportContext): ImportPreviewMode {
  if (current.pending) return current;
  const mode = { ...current, error: undefined };
  const rows = visibleImportRows(mode);
  const index = selectedImportIndex(mode, rows);
  const select = (next: number) => rows.length ? rows[Math.max(0, Math.min(rows.length - 1, next))].record.recordNumber : mode.selected;
  switch (intent.type) {
    case "importPreviewMoved": {
      if (mode.focus === "records" && (intent.delta > 0 || index > 0)) return { ...mode, selected: select(index + intent.delta) };
      const order = importFocusOrder(mode, context.workbook);
      const focus = order[Math.max(0, Math.min(order.length - 1, order.indexOf(mode.focus) + intent.delta))];
      // A path that was typed but not loaded would misdescribe the records below it.
      return { ...mode, focus: focus === "records" && !rows.length ? mode.focus : focus, pathBuffer: focus === "path" ? mode.pathBuffer : mode.path };
    }
    case "importPreviewPageChanged": return { ...mode, selected: select(index + intent.delta * intent.pageSize) };
    case "importPreviewFilterChanged": return { ...mode, filter: intent.filter, selected: filterImportRows(mode.rows, intent.filter)[0]?.record.recordNumber ?? 1 };
    case "importPathBufferChanged": return { ...mode, pathBuffer: intent.path };
    case "importTestDataToggled": return { ...mode, preserveTestData: !mode.preserveTestData };
    case "importRememberToggled": return { ...mode, remember: !mode.remember };
    case "importDetailToggled": return rows.length ? { ...mode, detailOpen: !mode.detailOpen } : mode;
    case "importRecordToggled": {
      const record = rows[index]?.record;
      if (!record?.entry) return mode;
      const excluded = mode.excluded.includes(record.recordNumber) ? mode.excluded.filter((number) => number !== record.recordNumber) : [...mode.excluded, record.recordNumber];
      return { ...mode, excluded, selected: record.recordNumber, rows: buildRows(mode.preview, mode.existing, excluded, context) };
    }
  }
}
