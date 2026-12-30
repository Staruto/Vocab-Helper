import type { WorkbookRow, WorkbookSummary } from "../../data/db.js";
import { GRAY_TIER_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { usableRows } from "../viewport.js";

type WorkbookProgress = { bar: string; label: string; color: "#777777" | "#e5c65f" | "green" };

export function parseDailyGoalInput(input: string): number | null {
  const value = input.trim();
  if (!value) return null;
  const goal = Number(value);
  if (!/^\d+$/.test(value) || !Number.isSafeInteger(goal) || goal <= 0) {
    throw new Error("Daily goal must be a positive whole number, or empty for no goal.");
  }
  return goal;
}

export function buildWorkbookProgress(workbook: Pick<WorkbookRow, "todayPracticeCount" | "dailyGoal">): WorkbookProgress {
  const { todayPracticeCount: count, dailyGoal: goal } = workbook;
  const filled = goal === null ? 0 : Math.floor(Math.min(count / goal, 1) * 10);
  return {
    bar: goal === null ? " ".repeat(10) : "━".repeat(filled) + "─".repeat(10 - filled),
    label: goal === null ? `Today ${count} words` : `Today ${count}/${goal}`,
    color: count === 0 ? "#777777" : goal !== null && count < goal ? "#e5c65f" : "green",
  };
}

export const countWords = (count: number): string => `${count} ${count === 1 ? "word" : "words"}`;

/** The line under a workbook's name. The review count is separate because it is the part that stands out. */
export function workbookDetail({ wordCount, dueCount, newCount }: Pick<WorkbookSummary, "wordCount" | "dueCount" | "newCount">): { words: string; due: string; rest: string } {
  if (wordCount === 0) return { words: "No words yet", due: "", rest: "" };
  const tested = newCount < wordCount;
  return {
    words: countWords(wordCount),
    due: dueCount ? `${dueCount} to review` : "",
    rest: [...(tested && !dueCount ? ["nothing to review"] : []), ...(newCount ? [`${newCount} new`] : [])].join(" · "),
  };
}

export function reviewSummary(workbooks: Pick<WorkbookSummary, "dueCount">[]): string {
  const due = workbooks.reduce((total, workbook) => total + workbook.dueCount, 0);
  return due ? `${countWords(due)} to review today` : "Nothing to review today";
}

export type WorkbookMenuLayout = {
  /** Blank rows above the title. */
  topRows: number;
  /** A short terminal shows one row per workbook, and leaves out the review summary and blank rows. */
  compact: boolean;
  /** Blank rows between workbooks, when every workbook fits with them. */
  spacious: boolean;
  /** Workbooks shown at once. */
  viewport: number;
};

export const WORKBOOK_MENU_WIDTH = 84;
const MIN_FULL_HEIGHT = 20;
const FULL_FIXED_ROWS = 8; // Title, review summary, blank row, scroll indicator, rule, create row, blank row, and key hints.
const COMPACT_FIXED_ROWS = 5; // Title, scroll indicator, rule, create row, and key hints.
const MAX_TOP_ROWS = 4;

export function workbookMenuLayout(terminalRows: number, workbookCount: number): WorkbookMenuLayout {
  const compact = terminalRows < MIN_FULL_HEIGHT;
  const room = usableRows(terminalRows) - (compact ? COMPACT_FIXED_ROWS : FULL_FIXED_ROWS);
  if (compact) return { topRows: 0, compact, spacious: false, viewport: Math.max(1, room) };
  const spaciousRows = workbookCount * 3 - 1;
  const spacious = spaciousRows <= room;
  const free = room - (spacious ? spaciousRows : workbookCount * 2);
  return { topRows: Math.max(0, Math.min(MAX_TOP_ROWS, Math.floor(free / 4))), compact, spacious, viewport: Math.floor(room / 2) };
}

export type KnowledgePart = { count: number; label: string; color: string; cells: number };

/** The workbook's words by tier, each with its share of a bar. A tier with any words gets at least one cell. */
export function buildKnowledge({ wordCount, newCount, yellowCount, redCount }: Pick<WorkbookSummary, "wordCount" | "newCount" | "yellowCount" | "redCount">, width: number): KnowledgePart[] {
  const parts = [
    { count: wordCount - newCount - yellowCount - redCount, label: "no mistakes", color: "green" },
    { count: yellowCount, label: "1-2 mistakes", color: YELLOW_TIER_COLOR },
    { count: redCount, label: "3+ mistakes", color: "red" },
    { count: newCount, label: "not tested yet", color: GRAY_TIER_COLOR },
  ].filter((part) => part.count > 0).map((part) => ({ ...part, cells: Math.max(1, Math.round(part.count / wordCount * width)) }));
  // The largest part takes up the rounding difference.
  const largest = parts.reduce<KnowledgePart | undefined>((best, part) => !best || part.cells > best.cells ? part : best, undefined);
  if (largest) largest.cells += width - parts.reduce((total, part) => total + part.cells, 0);
  return parts;
}

/** Puts the parts on as few lines as fit, two spaces apart. */
export function packKnowledge(parts: KnowledgePart[], width: number): KnowledgePart[][] {
  const lines: KnowledgePart[][] = [];
  let used = 0;
  for (const part of parts) {
    const length = 2 + knowledgeText(part).length;
    if (lines.length && used + 2 + length <= width) { lines[lines.length - 1].push(part); used += 2 + length; }
    else { lines.push([part]); used = length; }
  }
  return lines;
}

export const knowledgeText = ({ count, label }: Pick<KnowledgePart, "count" | "label">): string => `${count} ${label}`;

const LIST_WIDTH = 40;
const MIN_FULL_LIST_WIDTH = 48; // Fits a name with its progress bar, and the word counts below.
const PREVIEW_GAP = 5; // The line between the list and the preview, with two spaces on each side.
const MIN_PREVIEW_WIDTH = 48;
const MIN_PREVIEW_WIDTH_BESIDE_FULL_LIST = 60;
const MAX_PREVIEW_WIDTH = 80;
const MAX_PREVIEW_ROWS = 19;
const PREVIEW_FIXED_ROWS = 4; // Title, blank row, blank row, and key hints.
const LIST_FIXED_ROWS = 3; // Column titles or rule, scroll indicator, and create row.

export type WorkbookPreviewLayout = {
  topRows: number;
  compact: boolean;
  /** Shows the review summary of all workbooks under the title. */
  summary: boolean;
  /** Zero when the terminal is too narrow for both, so the preview takes the list's place. */
  listWidth: number;
  /** The list looks the same as without the preview. Otherwise it has one row per workbook, with only its review count. */
  fullList: boolean;
  /** Blank rows between workbooks in the full list. */
  spacious: boolean;
  /** Workbooks shown at once. */
  viewport: number;
  previewWidth: number;
  /** Rows of the list and the preview, the same for every workbook so nothing jumps. */
  rows: number;
};

export function workbookPreviewLayout(terminalColumns: number, terminalRows: number, workbookCount: number): WorkbookPreviewLayout {
  const compact = terminalRows < MIN_FULL_HEIGHT;
  const available = terminalColumns - 4;
  const fullList = !compact && available >= MIN_FULL_LIST_WIDTH + PREVIEW_GAP + MIN_PREVIEW_WIDTH_BESIDE_FULL_LIST;
  // The preview grows to its full width first, then the list to the width it has without the preview.
  const listWidth = fullList ? Math.max(MIN_FULL_LIST_WIDTH, Math.min(WORKBOOK_MENU_WIDTH, available - PREVIEW_GAP - MAX_PREVIEW_WIDTH))
    : available - LIST_WIDTH - PREVIEW_GAP >= MIN_PREVIEW_WIDTH ? LIST_WIDTH : 0;
  const previewWidth = Math.max(1, Math.min(MAX_PREVIEW_WIDTH, listWidth ? available - listWidth - PREVIEW_GAP : available));

  const fullRoom = Math.max(1, usableRows(terminalRows) - (compact ? PREVIEW_FIXED_ROWS - 2 : PREVIEW_FIXED_ROWS));
  const summary = fullRoom > MAX_PREVIEW_ROWS;
  const room = fullRoom - (summary ? 1 : 0);
  const spaciousRows = workbookCount * 3 - 1;
  const spacious = fullList && spaciousRows + LIST_FIXED_ROWS <= room;
  const itemRows = fullList ? (spacious ? spaciousRows : workbookCount * 2) : workbookCount;
  const rows = Math.min(room, Math.max(MAX_PREVIEW_ROWS, itemRows + LIST_FIXED_ROWS));
  const viewport = Math.max(1, fullList ? (spacious ? workbookCount : Math.floor((rows - LIST_FIXED_ROWS) / 2)) : rows - LIST_FIXED_ROWS);
  return { topRows: compact ? 0 : Math.min(MAX_TOP_ROWS, Math.floor((room - rows) / 4)), compact, summary, listWidth, fullList, spacious, viewport, previewWidth, rows };
}
