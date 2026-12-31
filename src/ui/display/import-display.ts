import type { ImportFieldChange } from "../../domain/import-plan.js";
import { formatImportIssue } from "../../domain/import.js";
import { savedWordNote } from "../../domain/saved-words.js";
import { diffWords } from "../../domain/text-diff.js";
import { changedWordCount, includedImportRows, type ImportPreviewMode, type ImportPreviewRow, type ImportTextCounts } from "../../state/import-preview.js";
import { displayWidth, graphemeWidth, padLine, splitGraphemes, truncate } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, DIFF_ADDED_COLOR, DIFF_ADDED_WORD_COLOR, DIFF_CHANGED_COLOR, DIFF_REMOVED_COLOR, DIFF_REMOVED_WORD_COLOR, DIFF_TEXT_COLOR, ERROR_COLOR, SHOWN_TEXT_COLOR, SUCCESS_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { usableRows } from "../viewport.js";

export type ImportLine = { text: string; color?: string };
type ImportSpan = ImportLine & { background?: string };
/** One terminal row about a record. Gaps separate fields, and are the first to go when space is short. */
export type ImportDetailRow = { spans: ImportSpan[]; gap?: boolean };

const SHORT_TERMINAL = 20;
const TALL_TERMINAL = 30;
const WIDE_TERMINAL = 110;
// Rule, title, filters, and footer.
const FRAME_ROWS = 4;
// Column headers and scroll indicator.
const LIST_FRAME_ROWS = 2;

export type ImportScreenLayout = {
  /** Wide terminals show the selected record beside the list instead of below it. */
  sideBySide: boolean;
  /** Tall terminals have blank rows between the parts of the screen. */
  spacious: boolean;
  listWidth: number;
  detailWidth: number;
  listRows: number;
  detailRows: number;
};

/** Short terminals keep one line about the selected record; Enter opens the rest. Details use the rows a short list leaves free. */
export function importScreenLayout(terminalRows: number, width: number, optionRows: number, records: number): ImportScreenLayout {
  const sideBySide = width >= WIDE_TERMINAL;
  const spacious = terminalRows >= TALL_TERMINAL;
  // Blank rows after the title, after the filters, before the footer, and above details that are below the list.
  const body = usableRows(terminalRows) - FRAME_ROWS - optionRows - (spacious ? sideBySide ? 3 : 4 : 0);
  const free = body - LIST_FRAME_ROWS;
  if (sideBySide) {
    const listWidth = Math.max(44, Math.min(60, Math.floor(width * 0.32)));
    return { sideBySide, spacious, listWidth, detailWidth: width - listWidth - 4, listRows: Math.max(1, free), detailRows: Math.max(1, body) };
  }
  const short = terminalRows < SHORT_TERMINAL;
  const listRows = Math.max(1, Math.min(free - (short ? 1 : Math.max(4, Math.min(16, Math.floor(free * 0.5)))), Math.max(1, records)));
  return { sideBySide, spacious, listWidth: width, detailWidth: width - 2, listRows, detailRows: short ? 1 : free - listRows };
}

export const plural = (count: number, noun: string) => `${count} ${noun}${count === 1 ? "" : "s"}`;
const clearsAnything = (row: ImportPreviewRow) => row.changes.some((change) => change.cleared.length > 0);

export function importRowStatus(row: ImportPreviewRow): ImportLine {
  if (row.status === "skipped") return { text: "Skipped !", color: ERROR_COLOR };
  const flag = row.record.issues.length || row.elsewhere ? " !" : "";
  if (row.excluded && row.elsewhere) return { text: `In ${row.elsewhere[0].workbookName}`, color: YELLOW_TIER_COLOR };
  if (row.excluded) return { text: `Left out${flag}`, color: AUXILIARY_TEXT_COLOR };
  if (row.status === "new") return { text: `New${flag}`, color: SUCCESS_COLOR };
  if (row.status === "unchanged") return { text: `Unchanged${flag}`, color: AUXILIARY_TEXT_COLOR };
  return clearsAnything(row) ? { text: `Changed, clears${flag}`, color: DANGER_COLOR } : { text: `Changed${flag}`, color: YELLOW_TIER_COLOR };
}

/** Row colors: a background for records that write something, and the bar of the selected row. */
export function importRowColors(row: ImportPreviewRow): { background?: string; bar: string } {
  if (row.excluded || row.status === "skipped" || row.status === "unchanged") return { bar: ACCENT_COLOR };
  if (row.status === "new") return { background: DIFF_ADDED_COLOR, bar: SHOWN_TEXT_COLOR };
  return clearsAnything(row) ? { background: DIFF_REMOVED_COLOR, bar: DANGER_COLOR } : { background: DIFF_CHANGED_COLOR, bar: YELLOW_TIER_COLOR };
}

/** Punctuation that may not start a line. */
const CLOSING_PUNCTUATION = /[、。，．！？；：」』）】〉》]/;

/** Wraps styled text, between words where it can. */
function wrapSpans(spans: ImportSpan[], width: number): ImportSpan[][] {
  const chars = spans.flatMap((span) => splitGraphemes(span.text).map((char) => ({ char, span, width: graphemeWidth(char) })));
  const rows: ImportSpan[][] = [];
  for (let start = 0; start < chars.length;) {
    let end = start;
    for (let used = 0; end < chars.length && (end === start || used + chars[end].width <= width); end++) used += chars[end].width;
    const breaksWord = (index: number) => [chars[index - 1], chars[index]].every(({ char, width: size }) => size < 2 && char !== " ");
    if (end < chars.length && breaksWord(end)) {
      let wordStart = end;
      while (wordStart > start && breaksWord(wordStart)) wordStart--;
      if (wordStart > start + (end - start) / 2) end = wordStart;
    }
    if (end < chars.length && end - start > 1 && CLOSING_PUNCTUATION.test(chars[end].char)) end--;
    const row: ImportSpan[] = [];
    let previous: ImportSpan | undefined;
    for (const { char, span } of chars.slice(start, end)) {
      if (span === previous) row[row.length - 1].text += char;
      else row.push({ ...span, text: char });
      previous = span;
    }
    rows.push(row);
    start = end;
    while (chars[start]?.char === " ") start++;
  }
  return rows;
}

export function importTextRows(lines: ImportLine[], width: number): ImportDetailRow[] {
  return lines.flatMap((line) => wrapSpans([line], Math.max(2, width)).map((spans) => ({ spans })));
}

/** A field as removed and added lines, like a code diff. */
function fieldRows(change: ImportFieldChange, labelWidth: number, width: number): ImportDetailRow[] {
  const { before, after } = diffWords(change.before, change.after);
  const sides = [
    { sign: "-", value: change.before, spans: before, background: DIFF_REMOVED_COLOR, highlight: DIFF_REMOVED_WORD_COLOR },
    { sign: "+", value: change.after, spans: after, background: DIFF_ADDED_COLOR, highlight: DIFF_ADDED_WORD_COLOR },
  ].filter((side) => side.value);
  const textWidth = Math.max(2, width - labelWidth - 4);
  return sides.flatMap(({ sign, spans, background, highlight }) => wrapSpans(spans.map((span) => ({ text: span.text, color: DIFF_TEXT_COLOR, background: span.changed ? highlight : background })), textWidth)
    .map((text, index) => ({ sign: index ? " " : sign, text, background })))
    .map(({ sign, text, background }, index): ImportDetailRow => ({ spans: [
      { text: padLine(index ? "" : `  ${truncate(change.label, labelWidth - 4)}`, labelWidth), color: AUXILIARY_TEXT_COLOR },
      { text: ` ${sign} `, color: DIFF_TEXT_COLOR, background },
      ...text,
      { text: " ".repeat(Math.max(0, textWidth + 1 - text.reduce((sum, span) => sum + displayWidth(span.text), 0))), background },
    ] }));
}

const tagNames = (value: string) => value.split(", ").filter(Boolean);
const counts = (values: number, tags: number) => [values ? plural(values, "value") : "", tags ? plural(tags, "tag") : ""].filter(Boolean).join(" and ");
const clearedCounts = (changes: ImportFieldChange[]) => counts(
  changes.filter((change) => change.kind === "value" && change.cleared.length).length,
  changes.reduce((sum, change) => sum + (change.kind === "tag" ? change.cleared.length : 0), 0),
);

function keptHeading(changes: ImportFieldChange[], isNew: boolean): string {
  const values = changes.filter((change) => change.kind === "value");
  const replaced = values.filter((change) => change.before).length;
  const added = counts(values.length - replaced, changes.reduce((sum, change) => sum + (change.kind === "tag" ? tagNames(change.after).length - tagNames(change.before).length : 0), 0));
  if (isNew) return `Adds a new word with ${added}`;
  return [replaced ? `Replaces ${plural(replaced, "value")}` : "", added ? `${replaced ? "adds" : "Adds"} ${added}` : ""].filter(Boolean).join(", ");
}

/** Explains one record, with the rows that matter most first. */
export function importDetailRows(row: ImportPreviewRow, width: number): ImportDetailRow[] {
  const issues = row.record.issues.map((issue): ImportLine => ({ text: formatImportIssue(issue), color: issue.kind === "invalid" ? ERROR_COLOR : YELLOW_TIER_COLOR }));
  if (row.status === "skipped") return importTextRows(issues.sort((left, right) => Number(right.color === ERROR_COLOR) - Number(left.color === ERROR_COLOR)), width);
  const isNew = row.status === "new";
  const labelWidth = Math.min(Math.max(0, ...row.changes.map((change) => displayWidth(change.label))) + 4, Math.max(8, Math.floor(width * 0.35)));
  const group = (heading: ImportLine, changes: ImportFieldChange[]) => changes.length
    ? [[...importTextRows([heading], width), ...fieldRows(changes[0], labelWidth, width)], ...changes.slice(1).map((change) => fieldRows(change, labelWidth, width))] : [];
  const cleared = row.changes.filter((change) => change.cleared.length);
  const kept = row.changes.filter((change) => !change.cleared.length);
  const notes = [...issues, ...(row.repeatsLine ? [{ text: `Repeats the word on line ${row.repeatsLine}. The later record wins.`, color: YELLOW_TIER_COLOR }] : [])];
  const blocks = [
    importTextRows([
      ...(row.elsewhere ? [{ text: `${savedWordNote(row.elsewhere)}.`, color: YELLOW_TIER_COLOR }] : []),
      ...(row.excluded ? [{ text: "Left out of this import. Press Space to include it.", color: AUXILIARY_TEXT_COLOR }] : []),
    ], width),
    ...group({ text: `Clears ${clearedCounts(cleared)}`, color: DANGER_COLOR }, cleared),
    importTextRows(notes, width),
    ...group({ text: keptHeading(kept, isNew) }, kept),
    row.changes.length ? [] : importTextRows([{ text: isNew ? "Adds the word with no other fields." : "Nothing changes.", color: AUXILIARY_TEXT_COLOR }], width),
  ].filter((block) => block.length);
  return blocks.flatMap((block, index) => index ? [{ spans: [], gap: true }, ...block] : block);
}

/** Fits rows into the detail area: gaps go first, then the overflow becomes a pointer to the full view. */
export function fitImportRows(rows: ImportDetailRow[], maxRows: number): ImportDetailRow[] {
  if (rows.length <= maxRows) return rows;
  const dense = rows.filter((row) => !row.gap);
  if (dense.length <= maxRows || maxRows < 2) return dense.slice(0, maxRows);
  return [...dense.slice(0, maxRows - 1), { spans: [{ text: `${dense.length - maxRows + 1} more lines. Press Enter to see all.`, color: AUXILIARY_TEXT_COLOR }] }];
}

/** What Ctrl+S will do. */
export function importSummaryLines(mode: ImportPreviewMode, short = false): ImportLine[] {
  if (mode.rows.length === 0) return [{ text: mode.pasted || mode.path ? `This ${mode.pasted ? "text" : "file"} has no records.` : "Type the path to a UTF-8 .txt file and press Enter.", color: AUXILIARY_TEXT_COLOR }];
  const included = includedImportRows(mode);
  const count = (status: ImportPreviewRow["status"]) => included.filter((row) => row.status === status).length;
  const clears = clearedCounts(included.flatMap((row) => row.changes));
  const skipped = mode.rows.filter((row) => row.status === "skipped").length;
  const ignored = (kind: string) => included.flatMap((row) => row.record.issues).filter((issue) => issue.kind === kind).length;
  const fields = ignored("ignored-field"); const unknownTags = ignored("ignored-tag");
  const elsewhere = mode.rows.filter((row) => row.excluded && row.elsewhere).length;
  const leftOut = mode.excluded.length - elsewhere;
  if (short) return [{ text: `Adds ${count("new")}, updates ${count("changed")}${clears ? ` (clears ${clears})` : ""}${skipped ? `, skips ${skipped}` : ""}${elsewhere ? `, leaves out ${elsewhere} in other workbooks` : ""}.`, color: clears ? DANGER_COLOR : undefined }];
  return [
    { text: `Ctrl+S adds ${plural(count("new"), "word")}, updates ${count("changed")}, and leaves ${count("unchanged")} unchanged.` },
    ...(clears ? [{ text: `Updates clear ${clears} missing from the ${mode.pasted ? "text" : "file"}. See Changed.`, color: DANGER_COLOR }] : []),
    ...(skipped ? [{ text: `Skips ${plural(skipped, "record")} that cannot be read. See Problems.`, color: ERROR_COLOR }] : []),
    ...(fields || unknownTags ? [{ text: `Ignores ${[fields ? plural(fields, "field") : "", unknownTags ? plural(unknownTags, "tag") : ""].filter(Boolean).join(" and ")}. See Problems.`, color: YELLOW_TIER_COLOR }] : []),
    ...(elsewhere ? [{ text: `Leaves out ${plural(elsewhere, "word")} that another workbook has. See Problems.`, color: YELLOW_TIER_COLOR }] : []),
    ...(leftOut ? [{ text: `Leaves out ${plural(leftOut, "record")}.`, color: AUXILIARY_TEXT_COLOR }] : []),
  ];
}

export function testDataDescription(mode: ImportPreviewMode): string {
  const count = changedWordCount(mode);
  if (!count) return "No saved words change";
  return mode.preserveTestData ? `for ${plural(count, "changed word")}` : `${plural(count, "changed word")} will start as untested`;
}

/** Rows for the text editor: what the title, source, rule, counts, and footer leave free. */
export function importTextLayout(terminalRows: number): { spacious: boolean; textRows: number } {
  const spacious = terminalRows >= TALL_TERMINAL;
  return { spacious, textRows: Math.max(1, usableRows(terminalRows) - 5 - (spacious ? 3 : 0)) };
}

/** Counts under the editor while the text is written. */
export function importTextSummary(records: number, counts: ImportTextCounts): string {
  if (!records) return "No records yet.";
  const parts = [["new", counts.new], ["changed", counts.changed], ["unchanged", counts.unchanged], ["in another workbook", counts.elsewhere], ["not readable yet", counts.skipped]] as const;
  return `${plural(records, "record")}: ${parts.filter(([, count]) => count).map(([label, count]) => `${count} ${label}`).join(", ")}`;
}
