import { readFile } from "node:fs/promises";
import { extname, resolve } from "node:path";
import { ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import { entryAttributes } from "./attributes.js";
import { vocabularyKey } from "./import-plan.js";

export type ImportDiagnosticKind = "ignored-field" | "ignored-tag" | "invalid" | "duplicate";
export type ImportDiagnostic = { recordNumber: number; line: number; kind: ImportDiagnosticKind; message: string };
export type PreparedImportEntry = ImportEntryInput & { recordNumber: number };
export type ImportRecordStatus = "ready" | "invalid" | "duplicate";
export type ImportPreviewRecord = {
  recordNumber: number;
  status: ImportRecordStatus;
  vocabulary: string;
  entry?: PreparedImportEntry;
  ignoredFieldCount: number;
  ignoredTagCount: number;
};
export type ImportPreviewFilter = "records" | "ready" | "invalid" | "duplicates";
export type ImportPreview = {
  totalRecords: number;
  entries: PreparedImportEntry[];
  skippedInvalid: number;
  skippedDuplicates: number;
  diagnostics: ImportDiagnostic[];
  records: ImportPreviewRecord[];
};

type Destination = { name: string } & (
  | { kind: "vocabulary" }
  | { kind: "meaning"; index: number }
  | { kind: "optional"; key: string }
  | { kind: "tags"; type: TagType }
);

/** Accepts paths wrapped in quotes, such as those from "Copy as path" on Windows. */
export function cleanImportPath(inputPath: string): string {
  const path = inputPath.trim();
  return /^(["']).+\1$/.test(path) ? path.slice(1, -1).trim() : path;
}

export async function loadLabeledTextFile(inputPath: string): Promise<{ path: string; text: string }> {
  const path = resolve(cleanImportPath(inputPath));
  if (extname(path).toLocaleLowerCase() !== ".txt") throw new Error("Import supports .txt files only.");
  const bytes = await readFile(path);
  let text: string;
  try {
    text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    throw new Error("Import files must contain valid UTF-8 text.");
  }
  return { path, text: text.replace(/^\uFEFF/, "") };
}

export function importFilePathsEqual(left: string, right: string | null): boolean {
  if (!right) return false;
  const resolvedLeft = resolve(left);
  const resolvedRight = resolve(right);
  return process.platform === "win32"
    ? resolvedLeft.toLocaleLowerCase() === resolvedRight.toLocaleLowerCase()
    : resolvedLeft === resolvedRight;
}

const foldName = (name: string) => name.trim().normalize("NFC").toLowerCase();

/** Finds a name as written first, and otherwise ignores case. More than one result means the name is ambiguous. */
function matchName<T extends { name: string }>(name: string, candidates: T[]): T[] {
  const exact = candidates.filter((candidate) => candidate.name.trim().normalize("NFC") === name.trim().normalize("NFC"));
  return exact.length ? exact : candidates.filter((candidate) => foldName(candidate.name) === foldName(name));
}

function editDistance(left: string[], right: string[]): number {
  let row = right.map((_, index) => index + 1);
  left.forEach((character, leftIndex) => {
    let diagonal = leftIndex; let previous = leftIndex + 1;
    row = right.map((other, index) => {
      const cost = Math.min(previous + 1, row[index] + 1, diagonal + (character === other ? 0 : 1));
      diagonal = row[index]; previous = cost;
      return cost;
    });
  });
  return right.length ? row[right.length - 1] : left.length;
}

function suggestion(name: string, candidates: Array<{ name: string }>): string {
  const letters = Array.from(foldName(name));
  let best: { name: string; distance: number } | undefined;
  for (const candidate of candidates) {
    const distance = editDistance(letters, Array.from(foldName(candidate.name)));
    // Short words have many near neighbors, so only a small part of the name may differ.
    if (distance <= 2 && distance * 3 <= letters.length && (!best || distance < best.distance)) best = { name: candidate.name, distance };
  }
  return best ? `. Did you mean "${best.name}"?` : "";
}

function splitLabel(line: string, destinations: Destination[]): { label: string; value: string } | null {
  const separators = [...line.matchAll(/[:：]/g)].map((match) => match.index);
  if (!separators.length) return null;
  // A field name may itself contain a colon, so prefer the first split that names a field.
  const index = separators.find((position) => matchName(line.slice(0, position), destinations).length > 0) ?? separators[0];
  return { label: line.slice(0, index).trim(), value: line.slice(index + 1).trim() };
}

/** Splits on commas, and on Japanese commas unless they are part of a tag's own name. */
function splitTagNames(value: string, tags: TagType["tags"]): string[] {
  return value.split(",").flatMap((name) => matchName(name, tags).length ? [name] : name.split("、")).map((name) => name.trim()).filter(Boolean);
}

/** Blocks of lines separated by blank lines, keeping each line's number in the file. */
function splitRecords(text: string): Array<Array<{ number: number; text: string }>> {
  const records: Array<Array<{ number: number; text: string }>> = [];
  let open = false;
  text.split(/\r\n?|\n/).forEach((raw, index) => {
    const line = raw.trim();
    if (!line) { open = false; return; }
    if (!open) records.push([]);
    open = true;
    records[records.length - 1].push({ number: index + 1, text: line });
  });
  return records;
}

export function parseLabeledTextImport(text: string, workbook: WorkbookRow, tagTypes: TagType[], existingVocabulary: string[]): ImportPreview {
  const records = splitRecords(text);
  const destinations: Destination[] = [
    { kind: "vocabulary", name: workbook.vocabularyLabel },
    ...workbook.meaningAttributes.map((field, index) => ({ kind: "meaning" as const, name: field.label, index })),
    ...entryAttributes(workbook.metadataAttributes).map((field) => ({ kind: "optional" as const, name: field.label, key: field.key })),
    ...tagTypes.map((type) => ({ kind: "tags" as const, name: type.name, type })),
  ];

  const seenVocabulary = new Set(existingVocabulary.map(vocabularyKey));
  const entries: PreparedImportEntry[] = [];
  const diagnostics: ImportDiagnostic[] = [];
  const previewRecords: ImportPreviewRecord[] = [];
  let skippedInvalid = 0;
  let skippedDuplicates = 0;

  records.forEach((record, recordIndex) => {
    const recordNumber = recordIndex + 1;
    let malformed = false;
    let vocabulary = "";
    let ignoredFieldCount = 0;
    let ignoredTagCount = 0;
    const meanings = workbook.meaningAttributes.map(() => "");
    const attributes: Record<string, string> = {};
    const tagIds: number[] = [];
    const filled = new Set<Destination>();
    const report = (line: number, kind: ImportDiagnosticKind, message: string) => {
      diagnostics.push({ recordNumber, line, kind, message });
      if (kind === "invalid") malformed = true;
      else if (kind === "ignored-field") ignoredFieldCount += 1;
      else if (kind === "ignored-tag") ignoredTagCount += 1;
    };

    for (const line of record) {
      const parts = splitLabel(line.text, destinations);
      if (!parts) { report(line.number, "invalid", `no ":" after a field name in "${line.text}"`); continue; }
      const { label, value } = parts;
      const matches = matchName(label, destinations);
      if (matches.length === 0) { report(line.number, "ignored-field", `unknown field "${label}"${suggestion(label, destinations)}`); continue; }
      if (matches.length > 1) { report(line.number, "ignored-field", `"${label}" matches more than one field`); continue; }
      const destination = matches[0];
      if (filled.has(destination)) { report(line.number, "invalid", `field "${destination.name}" appears more than once`); continue; }
      filled.add(destination);
      if (destination.kind === "vocabulary") vocabulary = value;
      else if (destination.kind === "meaning") meanings[destination.index] = value;
      else if (destination.kind === "optional") attributes[destination.key] = value;
      else {
        const { name: typeName, tags } = destination.type;
        for (const tagName of splitTagNames(value, tags)) {
          const found = matchName(tagName, tags);
          if (found.length === 1) tagIds.push(found[0].id);
          else report(line.number, "ignored-tag", found.length ? `"${tagName}" matches more than one ${typeName} tag` : `unknown ${typeName} tag "${tagName}"${suggestion(tagName, tags)}`);
        }
      }
    }

    const firstLine = record[0].number;
    if (!vocabulary) report(firstLine, "invalid", `missing required field "${workbook.vocabularyLabel}"`);

    if (malformed) {
      skippedInvalid += 1;
      previewRecords.push({ recordNumber, status: "invalid", vocabulary: vocabulary || "<missing vocabulary>", ignoredFieldCount, ignoredTagCount });
      return;
    }
    const entry = { recordNumber, vocabulary, meanings, attributes, tagIds: [...new Set(tagIds)] };
    const duplicate = seenVocabulary.has(vocabularyKey(vocabulary));
    if (duplicate) {
      report(firstLine, "duplicate", `duplicate vocabulary "${vocabulary}"`);
      skippedDuplicates += 1;
    }
    seenVocabulary.add(vocabularyKey(vocabulary));
    entries.push(entry);
    previewRecords.push({ recordNumber, status: duplicate ? "duplicate" : "ready", vocabulary, entry, ignoredFieldCount, ignoredTagCount });
  });

  return { totalRecords: records.length, entries, skippedInvalid, skippedDuplicates, diagnostics, records: previewRecords };
}

export function formatImportDiagnostic(diagnostic: ImportDiagnostic): string {
  return `Line ${diagnostic.line}: ${diagnostic.message}`;
}

export function importPreviewRecords(preview: ImportPreview, filter: ImportPreviewFilter): ImportPreviewRecord[] {
  if (filter === "records") return preview.records;
  const status = filter === "duplicates" ? "duplicate" : filter;
  return preview.records.filter((record) => record.status === status);
}

export const IMPORT_EXIT_CHOICES = [
  "Save Changes (Preserve Test Data)",
  "Save Changes (Reset Test Data)",
  "Discard Changes",
  "Return to Preview",
] as const;

export function formatImportPreviewFilter(label: string, selected: boolean): string {
  return selected ? ` ${label} ` : label;
}

export function importPreviewWordCount(preview: ImportPreview, filter: ImportPreviewFilter): string {
  const count = importPreviewRecords(preview, filter).length;
  return `${count} ${count === 1 ? "word" : "words"}`;
}

export function paginateImportPreview(preview: ImportPreview, filter: ImportPreviewFilter, requestedPage: number, pageSize: number): { records: ImportPreviewRecord[]; pageIndex: number; pageCount: number } {
  const filtered = importPreviewRecords(preview, filter);
  const safePageSize = Math.max(1, pageSize);
  const pageCount = Math.max(1, Math.ceil(filtered.length / safePageSize));
  const pageIndex = Math.max(0, Math.min(requestedPage, pageCount - 1));
  return { records: filtered.slice(pageIndex * safePageSize, pageIndex * safePageSize + safePageSize), pageIndex, pageCount };
}

/** Short terminals drop the blank rows and let an error replace the ignored-field counts. */
export function isCompactImportPreview(terminalRows: number): boolean {
  return terminalRows < 20;
}

export function importPreviewPageSize(terminalRows: number, hasError: boolean): number {
  // Leave room below the output so Ink can erase the preview correctly when the screen changes.
  const compact = isCompactImportPreview(terminalRows);
  return Math.max(1, terminalRows - (compact ? 13 : hasError ? 17 : 16));
}

export function shouldPromptToSaveImportPath(importedPath: string, savedPath: string | null): boolean {
  return !importFilePathsEqual(importedPath, savedPath);
}

export function formatImportPreviewRecord(record: ImportPreviewRecord): string {
  const marker = record.status === "ready" ? "+" : record.status === "invalid" ? "!" : "=";
  const suffix = [
    record.ignoredFieldCount ? `+${record.ignoredFieldCount} ignored field${record.ignoredFieldCount === 1 ? "" : "s"}` : "",
    record.ignoredTagCount ? `+${record.ignoredTagCount} ignored tag${record.ignoredTagCount === 1 ? "" : "s"}` : "",
  ].filter(Boolean);
  return `${marker} ${record.vocabulary}${suffix.length ? ` (${suffix.join(", ")})` : ""}`;
}

export function buildImportPreviewLines(preview: ImportPreview, filter: ImportPreviewFilter = "records"): string[] {
  const ignoredFields = preview.diagnostics.filter((item) => item.kind === "ignored-field").length;
  const ignoredTags = preview.diagnostics.filter((item) => item.kind === "ignored-tag").length;
  const rows = importPreviewRecords(preview, filter).map(formatImportPreviewRecord);
  return [
    `Records: ${preview.totalRecords} | Ready: ${preview.records.filter((record) => record.status === "ready").length} | Invalid: ${preview.skippedInvalid} | Duplicates: ${preview.skippedDuplicates}`,
    `Ignored fields: ${ignoredFields} | Ignored tags: ${ignoredTags}`,
    ...(rows.length ? rows : ["No records in this category."]),
  ];
}
