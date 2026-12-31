import { readFile } from "node:fs/promises";
import { extname, resolve } from "node:path";
import { ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import { entryAttributes } from "./attributes.js";

export type ImportIssueKind = "invalid" | "ignored-field" | "ignored-tag";
/** An invalid issue skips the whole record; the others only drop one field or tag. */
export type ImportIssue = { line: number; kind: ImportIssueKind; message: string };
export type ImportRecord = {
  recordNumber: number;
  /** Line in the file or pasted text where the record starts. */
  line: number;
  vocabulary: string;
  /** Missing when the record is invalid. */
  entry?: ImportEntryInput;
  issues: ImportIssue[];
};
export type ImportPreview = { records: ImportRecord[]; entries: ImportEntryInput[]; issues: ImportIssue[] };

/** A field or tag type that a line can fill in. */
export type RecordField = { name: string } & (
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

export function splitLabel(line: string, destinations: RecordField[]): { label: string; value: string } | null {
  const separators = [...line.matchAll(/[:：]/g)].map((match) => match.index);
  if (!separators.length) return null;
  // A field name may itself contain a colon, so prefer the first split that names a field.
  const index = separators.find((position) => matchName(line.slice(0, position), destinations).length > 0) ?? separators[0];
  return { label: line.slice(0, index).trim(), value: line.slice(index + 1).trim() };
}

/** Splits on commas, `,` or `、`, unless they are part of a tag's own name. */
function splitTagNames(value: string, tags: TagType["tags"]): string[] {
  const parts = value.split(/([,、])/);
  const names: string[] = [];
  for (let start = 0; start < parts.length;) {
    let end = parts.length;
    while (end > start + 1 && !matchName(parts.slice(start, end).join(""), tags).length) end -= 2;
    names.push(parts.slice(start, end).join("").trim());
    start = end + 1;
  }
  return names.filter(Boolean);
}

type RecordLine = { number: number; text: string };

/** Blocks of lines separated by blank lines, keeping each line's number in the file. */
function splitRecords(text: string): RecordLine[][] {
  const records: RecordLine[][] = [];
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

/** Everything a line can fill in, in the order the workbook shows it. */
export function recordFields(workbook: WorkbookRow, tagTypes: TagType[]): RecordField[] {
  return [
    { kind: "vocabulary", name: workbook.vocabularyLabel },
    ...workbook.meaningAttributes.map((field, index) => ({ kind: "meaning" as const, name: field.label, index })),
    ...entryAttributes(workbook.metadataAttributes).map((field) => ({ kind: "optional" as const, name: field.label, key: field.key })),
    ...tagTypes.map((type) => ({ kind: "tags" as const, name: type.name, type })),
  ];
}

/** A record with every field name and no values. */
export function blankImportRecord(workbook: WorkbookRow, tagTypes: TagType[]): string {
  return recordFields(workbook, tagTypes).map((field) => `${field.name}: `).join("\n");
}

export type RecordContent = ImportEntryInput & {
  issues: ImportIssue[];
  /** The field that each line fills in, by line number. */
  fields: Map<number, RecordField>;
};

/**
 * Reads the lines of one record. With `sharedNames`, fields that have the same name take the lines with that name in order,
 * which only works where every field has a line; without it such lines are reported.
 */
export function readRecord(record: RecordLine[], destinations: RecordField[], sharedNames = false): RecordContent {
  const issues: ImportIssue[] = [];
  const fields = new Map<number, RecordField>();
  let vocabulary = "";
  const meanings = destinations.filter(({ kind }) => kind === "meaning").map(() => "");
  const attributes: Record<string, string> = {};
  const tagIds: number[] = [];
  const filled = new Set<RecordField>();
  const report = (line: number, kind: ImportIssueKind, message: string) => { issues.push({ line, kind, message }); };

  for (const line of record) {
    const parts = splitLabel(line.text, destinations);
    if (!parts) { report(line.number, "invalid", `no ":" after a field name in "${line.text}"`); continue; }
    const { label, value } = parts;
    const matches = matchName(label, destinations);
    if (matches.length === 0) { report(line.number, "ignored-field", `unknown field "${label}"${suggestion(label, destinations)}`); continue; }
    if (matches.length > 1 && !sharedNames) { report(line.number, "ignored-field", `"${label}" matches more than one field`); continue; }
    const destination = matches.find((field) => !filled.has(field)) ?? matches[0];
    if (filled.has(destination)) { report(line.number, "invalid", `field "${destination.name}" appears more than once`); continue; }
    filled.add(destination);
    fields.set(line.number, destination);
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
  return { vocabulary, meanings, attributes, tagIds: [...new Set(tagIds)], issues, fields };
}

export function parseLabeledTextImport(text: string, workbook: WorkbookRow, tagTypes: TagType[]): ImportPreview {
  const destinations = recordFields(workbook, tagTypes);
  const parsed = splitRecords(text).map((record, index): ImportRecord => {
    const { issues, fields: _, ...entry } = readRecord(record, destinations);
    const line = record[0].number;
    if (!entry.vocabulary) issues.push({ line, kind: "invalid", message: `missing required field "${workbook.vocabularyLabel}"` });
    const valid = !issues.some((issue) => issue.kind === "invalid");
    return { recordNumber: index + 1, line, vocabulary: entry.vocabulary, issues, ...(valid ? { entry } : {}) };
  });
  return { records: parsed, entries: parsed.flatMap((record) => record.entry ?? []), issues: parsed.flatMap((record) => record.issues) };
}

export function formatImportIssue(issue: ImportIssue): string {
  return `Line ${issue.line}: ${issue.message}`;
}
