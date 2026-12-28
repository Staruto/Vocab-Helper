import type { ImportFieldChange } from "../../domain/import-plan.js";
import { formatImportIssue } from "../../domain/import.js";
import { changedWordCount, includedImportRows, type ImportPreviewMode, type ImportPreviewRow } from "../../state/import-preview.js";
import { displayWidth, sliceToWidth, truncate } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, DANGER_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { usableRows } from "../viewport.js";

export type ImportLine = { text: string; color?: string };

const SHORT_TERMINAL = 20;
// Title, three option rows, rule, filters, column headers, scroll indicator, and footer.
const FIXED_ROWS = 9;

/** Short terminals keep one line about the selected record; Enter opens the rest. */
export function importScreenLayout(terminalRows: number): { listRows: number; detailRows: number } {
  const free = usableRows(terminalRows) - FIXED_ROWS;
  const detailRows = terminalRows < SHORT_TERMINAL ? 1 : Math.max(4, Math.min(8, Math.floor(free * 0.4)));
  return { detailRows, listRows: Math.max(1, free - detailRows) };
}

const plural = (count: number, noun: string) => `${count} ${noun}${count === 1 ? "" : "s"}`;
const clearsAnything = (row: ImportPreviewRow) => row.changes.some((change) => change.cleared.length > 0);

export function importRowStatus(row: ImportPreviewRow): ImportLine {
  if (row.status === "skipped") return { text: "Skipped !", color: "red" };
  const flag = row.record.issues.length ? " !" : "";
  if (row.excluded) return { text: `Left out${flag}`, color: AUXILIARY_TEXT_COLOR };
  if (row.status === "new") return { text: `New${flag}`, color: "green" };
  if (row.status === "unchanged") return { text: `Unchanged${flag}`, color: AUXILIARY_TEXT_COLOR };
  return clearsAnything(row) ? { text: `Changed, clears${flag}`, color: DANGER_COLOR } : { text: `Changed${flag}`, color: YELLOW_TIER_COLOR };
}

function changeLine(change: ImportFieldChange, isNew: boolean, width: number): ImportLine {
  const label = `${change.label}: `;
  const removed = change.kind === "tag" && change.after && change.cleared.length ? ` (removes ${change.cleared.join(", ")})` : "";
  const color = change.cleared.length ? DANGER_COLOR : undefined;
  if (isNew) return { text: label + change.after };
  const before = change.before || "(empty)"; const after = change.after || "cleared";
  const room = width - displayWidth(label) - displayWidth(removed) - 3;
  if (displayWidth(before) + displayWidth(after) <= room) return { text: `${label}${before} → ${after}${removed}`, color };
  // Share the width, so a long old value cannot push the new one off the line.
  const beforeWidth = Math.max(Math.floor(room / 2), room - displayWidth(after));
  const shownBefore = truncate(before, Math.max(4, beforeWidth));
  return { text: `${label}${shownBefore} → ${truncate(after, Math.max(4, room - displayWidth(shownBefore)))}${removed}`, color };
}

/** Explains one record, with the lines that matter most first. An infinite width never shortens a value. */
export function importDetailLines(row: ImportPreviewRow, width: number): ImportLine[] {
  const issues = row.record.issues.map((issue): ImportLine => ({ text: formatImportIssue(issue), color: issue.kind === "invalid" ? "red" : YELLOW_TIER_COLOR }));
  if (row.status === "skipped") return issues.sort((left, right) => Number(right.color === "red") - Number(left.color === "red"));
  const lines = (changes: ImportFieldChange[]) => changes.map((change) => changeLine(change, row.status === "new", width));
  return [
    ...(row.excluded ? [{ text: "Left out of this import. Press Space to include it.", color: AUXILIARY_TEXT_COLOR }] : []),
    ...lines(row.changes.filter((change) => change.cleared.length)),
    ...issues,
    ...(row.repeatsLine ? [{ text: `Repeats the word on line ${row.repeatsLine}. The later record wins.`, color: YELLOW_TIER_COLOR }] : []),
    ...lines(row.changes.filter((change) => !change.cleared.length)),
    ...(row.changes.length ? [] : [{ text: row.status === "new" ? "Adds the word with no other fields." : "Nothing changes.", color: AUXILIARY_TEXT_COLOR }]),
  ];
}

/** Fits lines into the detail area, replacing the overflow with a pointer to the full view. */
export function fitImportLines(lines: ImportLine[], maxRows: number): ImportLine[] {
  if (lines.length <= maxRows || maxRows < 2) return lines.slice(0, maxRows);
  return [...lines.slice(0, maxRows - 1), { text: `${lines.length - maxRows + 1} more. Press Enter to see all.`, color: AUXILIARY_TEXT_COLOR }];
}

export function wrapImportLine(line: ImportLine, width: number): ImportLine[] {
  const rows: ImportLine[] = [];
  for (let rest = line.text; rest;) {
    const part = sliceToWidth(rest, Math.max(2, width));
    rows.push({ ...line, text: part });
    rest = rest.slice(part.length);
  }
  return rows;
}

/** What Ctrl+S will do. */
export function importSummaryLines(mode: ImportPreviewMode, short = false): ImportLine[] {
  if (mode.rows.length === 0) return [{ text: "This file has no records.", color: AUXILIARY_TEXT_COLOR }];
  const included = includedImportRows(mode);
  const count = (status: ImportPreviewRow["status"]) => included.filter((row) => row.status === status).length;
  const cleared = included.flatMap((row) => row.changes);
  const values = cleared.filter((change) => change.kind === "value" && change.cleared.length).length;
  const tags = cleared.reduce((sum, change) => sum + (change.kind === "tag" ? change.cleared.length : 0), 0);
  const clears = [values ? plural(values, "value") : "", tags ? plural(tags, "tag") : ""].filter(Boolean).join(" and ");
  const skipped = mode.rows.filter((row) => row.status === "skipped").length;
  const ignored = (kind: string) => included.flatMap((row) => row.record.issues).filter((issue) => issue.kind === kind).length;
  const fields = ignored("ignored-field"); const unknownTags = ignored("ignored-tag");
  if (short) return [{ text: `Adds ${count("new")}, updates ${count("changed")}${clears ? ` (clears ${clears})` : ""}${skipped ? `, skips ${skipped}` : ""}.`, color: clears ? DANGER_COLOR : undefined }];
  return [
    { text: `Ctrl+S adds ${plural(count("new"), "word")}, updates ${count("changed")}, and leaves ${count("unchanged")} unchanged.` },
    ...(clears ? [{ text: `Updates clear ${clears} missing from the file. See Changed.`, color: DANGER_COLOR }] : []),
    ...(skipped ? [{ text: `Skips ${plural(skipped, "record")} that cannot be read. See Problems.`, color: "red" }] : []),
    ...(fields || unknownTags ? [{ text: `Ignores ${[fields ? plural(fields, "field") : "", unknownTags ? plural(unknownTags, "tag") : ""].filter(Boolean).join(" and ")}. See Problems.`, color: YELLOW_TIER_COLOR }] : []),
    ...(mode.excluded.length ? [{ text: `Leaves out ${plural(mode.excluded.length, "record")}.`, color: AUXILIARY_TEXT_COLOR }] : []),
  ];
}

export function testDataDescription(mode: ImportPreviewMode): string {
  const count = changedWordCount(mode);
  if (!count) return "No saved words change";
  return mode.preserveTestData ? `for ${plural(count, "changed word")}` : `${plural(count, "changed word")} will start as untested`;
}
