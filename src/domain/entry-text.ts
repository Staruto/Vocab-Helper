import type { EntryRow, ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import { entryAttributes } from "./attributes.js";
import { importFieldChanges } from "./import-plan.js";
import { readRecord, recordFields, splitLabel, type RecordContent, type RecordField } from "./import.js";

/** What a workbook's words consist of, for reading and writing one word as text. */
export type EntryTextContext = { workbook: WorkbookRow; tagTypes: TagType[] };
export type TextPosition = { text: string; cursor: number };

function fieldValue(field: RecordField, entry: ImportEntryInput): string {
  if (field.kind === "vocabulary") return entry.vocabulary;
  if (field.kind === "meaning") return entry.meanings[field.index] ?? "";
  if (field.kind === "optional") return entry.attributes[field.key] ?? "";
  return field.type.tags.filter((tag) => entry.tagIds.includes(tag.id)).map((tag) => tag.name).join(", ");
}

const fieldLine = (field: RecordField, value: string): string => `${field.name}: ${value}`;
const entryContent = ({ vocabulary, meanings, attributes, tags }: EntryRow): ImportEntryInput => ({ vocabulary, meanings, attributes, tagIds: tags.map((tag) => tag.id) });

function fieldValues(entry: EntryRow | null, { workbook, tagTypes }: EntryTextContext): Array<{ field: RecordField; value: string }> {
  const content = entry && entryContent(entry);
  return recordFields(workbook, tagTypes).map((field) => ({ field, value: content ? fieldValue(field, content).trim().replace(/\s*[\r\n]+\s*/g, " ") : "" }));
}

/** A word as the text that an import reads, with a line for every field, also the empty ones. */
export function formatEntryText(entry: EntryRow | null, context: EntryTextContext): string {
  return fieldValues(entry, context).map(({ field, value }) => fieldLine(field, value)).join("\n");
}

/**
 * A word as the text that an import reads, for use outside its workbook. Empty fields are left out, which means the same to an import.
 * Only fields that share a name all keep their line, because their order tells them apart.
 */
export function exportEntryText(entry: EntryRow, context: EntryTextContext): string {
  const values = fieldValues(entry, context);
  const sharesName = (field: RecordField) => values.some((other) => other.field !== field && other.field.name === field.name);
  return values.filter(({ field, value }) => value || sharesName(field)).map(({ field, value }) => fieldLine(field, value)).join("\n");
}

/** Words as the text of a file that an import reads. */
export function exportWorkbookText(entries: EntryRow[], context: EntryTextContext): string {
  return `${entries.map((entry) => exportEntryText(entry, context)).join("\n\n")}\n`;
}

const textLines = (text: string) => text.split("\n").map((line, index) => ({ number: index + 1, text: line.trim() })).filter((line) => line.text);

/** Reads the text of one word. Blank lines mean nothing here, unlike in an import, where they separate words. */
export function readEntryText(text: string, { workbook, tagTypes }: EntryTextContext): RecordContent {
  const content = readRecord(textLines(text), recordFields(workbook, tagTypes), true);
  const attributes = Object.fromEntries(entryAttributes(workbook.metadataAttributes).map(({ key }) => [key, content.attributes[key] ?? ""]));
  return { ...content, attributes };
}

export type EntryTextChanges = { /** Names of the fields with another value. */ changed: string[]; /** Names of the fields that lose their value. */ cleared: string[]; /** Numbers of the lines with another value. */ lines: Set<number> };

/** Compares the text of a word with the text it started from. */
export function compareEntryText(before: RecordContent, after: RecordContent, { workbook, tagTypes }: EntryTextContext): EntryTextChanges {
  const word = before.vocabulary === after.vocabulary ? [] : [{ label: workbook.vocabularyLabel, before: before.vocabulary, after: after.vocabulary }];
  const changes = [...word, ...importFieldChanges({ status: "changed", target: { id: null }, before, after }, workbook, tagTypes)];
  return {
    changed: changes.filter((change) => change.after).map((change) => change.label),
    cleared: changes.filter((change) => !change.after).map((change) => change.label),
    lines: new Set([...after.fields].filter(([, field]) => fieldValue(field, before) !== fieldValue(field, after)).map(([line]) => line)),
  };
}

/** Length of the field name that a line starts with, including its colon, or 0 for a line without a known one. */
export function fieldNameLength(line: string, { workbook, tagTypes }: EntryTextContext): number {
  const fields = recordFields(workbook, tagTypes);
  const parts = splitLabel(line, fields);
  if (!parts || !readRecord([{ number: 1, text: line }], fields, true).fields.size) return 0;
  return line.indexOf(parts.label) + parts.label.length + /^\s*[:：]/.exec(line.slice(line.indexOf(parts.label) + parts.label.length))![0].length;
}

const lineIndexAt = ({ text, cursor }: TextPosition): number => text.slice(0, cursor).split("\n").length - 1;

/** The tag type whose line the caret is on. */
export function tagTypeAt(position: TextPosition, context: EntryTextContext): TagType | null {
  const field = readEntryText(position.text, context).fields.get(lineIndexAt(position) + 1);
  return field?.kind === "tags" ? field.type : null;
}

/** Puts values on the lines of their fields, or on new lines at the end, with the caret after the last one. */
function fillFields(text: string, values: Array<{ field: RecordField; value: string }>, context: EntryTextContext): TextPosition {
  const lines = text.split("\n");
  const lineOf = new Map([...readRecord(textLines(text), recordFields(context.workbook, context.tagTypes), true).fields].map(([line, { name, kind }]) => [`${kind} ${name}`, line - 1]));
  let last = 0;
  for (const { field, value } of values) {
    const line = fieldLine(field, value);
    const index = lineOf.get(`${field.kind} ${field.name}`);
    if (index !== undefined) lines[last = index] = line;
    else {
      while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
      last = lines.push(line) - 1;
    }
  }
  return { text: lines.join("\n"), cursor: lines.slice(0, last + 1).join("\n").length };
}

/** Writes the chosen tags of one type to its line. */
export function setEntryTextTags(text: string, type: TagType, tagIds: number[], context: EntryTextContext): TextPosition {
  const field = recordFields(context.workbook, context.tagTypes).find((item) => item.kind === "tags" && item.type.id === type.id)!;
  return fillFields(text, [{ field, value: type.tags.filter((tag) => tagIds.includes(tag.id)).map((tag) => tag.name).join(", ") }], context);
}

/** Adds an empty line for every field that has none, with the caret on the first. */
export function addMissingFields(position: TextPosition, context: EntryTextContext): TextPosition {
  const present = new Set([...readEntryText(position.text, context).fields.values()].map(({ kind, name }) => `${kind} ${name}`));
  const missing = recordFields(context.workbook, context.tagTypes).filter(({ kind, name }) => !present.has(`${kind} ${name}`)).map((field) => fieldLine(field, ""));
  if (!missing.length) return position;
  const before = position.text.trimEnd() ? `${position.text.trimEnd()}\n` : "";
  return { text: before + missing.join("\n"), cursor: before.length + missing[0].length };
}

/**
 * Where pasted text goes when it already names its fields, so that the names on the page are never in its way. A whole word replaces
 * the text; some of its fields replace only their own lines, wherever the caret is. Other text gives null, and is inserted at the caret like typed text.
 */
export function pasteEntryText(text: string, pasted: string, context: EntryTextContext): TextPosition | null {
  const lines = textLines(pasted);
  if (!lines.length) return null;
  const fields = recordFields(context.workbook, context.tagTypes);
  const read = readRecord(lines, fields, true);
  const named = [...read.fields.values()];
  if (lines.length > 1 && (named.some(({ kind }) => kind === "vocabulary") || (named.length > 1 && named.length < lines.length))) {
    const whole = pasted.replace(/^\s*\n/, "").trimEnd();
    return { text: whole, cursor: whole.length };
  }
  if (named.length < lines.length) return null;
  return fillFields(text, lines.map((line) => ({ field: read.fields.get(line.number)!, value: splitLabel(line.text, fields)!.value })), context);
}
