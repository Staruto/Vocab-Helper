import type { WorkbookRow, WorkbookSummary } from "../../data/db.js";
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

const countWords = (count: number): string => `${count} ${count === 1 ? "word" : "words"}`;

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
