import type { WorkbookSummary } from "../../data/db.js";
import { addCalendarDays } from "../../domain/calendar.js";
import { TEST_TYPE_NAMES, type TypeScore } from "../../domain/questions.js";
import { displayWidth } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, GRAY_TIER_COLOR, GREEN_TIER_COLOR, STARRED_COLOR, TABLE_LINE_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import type { EntrySpan } from "./entry-rows.js";
import { RIGHT_COLOR, TEST_WIDTH } from "./practice-display.js";
import { WEEKDAYS, type PracticeProfile } from "./profile-display.js";
import { buildKnowledge, buildWorkbookProgress, countWords, knowledgeText, packKnowledge, progressBar } from "./workbook-display.js";

type Row = EntrySpan[];

/** Days that the scores of the test types cover, with today. */
export const SCORE_DAYS = 30;
/** Days that the chart of coming reviews covers, from tomorrow on. */
export const COMING_DAYS = 14;
/** From this width on, the page has two columns. */
const TWO_COLUMN_WIDTH = 100;
const COLUMN_GAP: EntrySpan = { text: "  │  ", color: TABLE_LINE_COLOR };
const CHART_BAR_ROWS = 6;
const MIN_DAY_WIDTH = 3; // A weekday's name.
const MAX_DAY_WIDTH = 4;
const SCORE_LABEL_WIDTH = 11;
const SCORE_COUNT_WIDTH = 12;
const PERCENT_WIDTH = 6;
const MAX_SCORE_BAR_WIDTH = 30;
const EIGHTHS = " ▁▂▃▄▅▆▇█";

const dim = (text: string): EntrySpan => ({ text, color: AUXILIARY_TEXT_COLOR });
const bright = (text: string): EntrySpan => ({ text, color: "white" });
const countDays = (count: number): string => `${count} ${count === 1 ? "day" : "days"}`;
const rowWidth = (row: Row): number => row.reduce((width, { text }) => width + displayWidth(text), 0);

/** A bar from `progressBar`, with its undone part as a dim line. */
function barSpans(bar: string, color: string): Row {
  const done = bar.replace(/─+$/, "");
  return [{ text: done, color }, { text: bar.slice(done.length), color: TABLE_LINE_COLOR }];
}

export type ProfileLayout = { width: number; /** Zero on a page with one column. */ leftWidth: number; rightWidth: number; calendarWidth: number; showChart: boolean };

/** The page with the chart of coming reviews, or without it and with a calendar across the whole page. */
export function profileLayout(terminalColumns: number, showChart: boolean): ProfileLayout {
  const width = Math.max(1, Math.min(TEST_WIDTH, terminalColumns - 4)); // As wide as a test.
  if (width < TWO_COLUMN_WIDTH) return { width, leftWidth: 0, rightWidth: width, calendarWidth: width, showChart };
  // As wide as the chart, whose columns get wider where the calendar still has room for about half a year.
  const leftWidth = COMING_DAYS * ((width === TEST_WIDTH ? MAX_DAY_WIDTH : MIN_DAY_WIDTH) + 1) - 1;
  const rightWidth = width - leftWidth - COLUMN_GAP.text.length;
  return { width, leftWidth, rightWidth, calendarWidth: showChart ? rightWidth : width, showChart };
}

/** How many words come due on each coming day, as upright bars with their numbers on top. Without any, there is no chart. */
export function reviewChart(coming: number[], today: string, width: number): Row[] {
  const days = coming.slice(0, Math.floor((width + 1) / (MIN_DAY_WIDTH + 1)));
  const most = Math.max(0, ...days);
  if (most === 0) return [];
  const dayWidth = Math.min(MAX_DAY_WIDTH, Math.floor((width + 1) / days.length) - 1);
  const center = (text: string): string => `${" ".repeat(Math.max(0, Math.floor((dayWidth - text.length) / 2)))}${text}`;
  const columns = (texts: string[]): string[] => texts.map((text, day) => day < texts.length - 1 ? text.padEnd(dayWidth + 1) : text.padEnd(dayWidth));
  const heights = days.map((count) => count ? Math.max(1, Math.round(count / most * CHART_BAR_ROWS * 8)) : 0);
  const rows = Array.from({ length: CHART_BAR_ROWS + 1 }, (_, index): Row => {
    const level = CHART_BAR_ROWS - index; // Rows below this one.
    const onTop = heights.map((height) => level === Math.ceil(height / 8)); // The number stands on its bar.
    const texts = days.map((count, day) => onTop[day] ? center(String(count)) : EIGHTHS[Math.max(0, Math.min(8, heights[day] - level * 8))].repeat(dayWidth));
    return columns(texts).map((text, day) => ({ text, color: !onTop[day] ? ACCENT_COLOR : days[day] ? "white" : GRAY_TIER_COLOR }));
  });
  const dates = days.map((_, index) => addCalendarDays(today, index + 1));
  const weekdays = dates.map((day) => WEEKDAYS[(new Date(`${day}T00:00:00.000Z`).getUTCDay() + 6) % 7]);
  return [...rows, [dim(columns(weekdays).join(""))], [{ text: columns(dates.map((day) => center(String(Number(day.slice(8)))))).join(""), color: GRAY_TIER_COLOR }]];
}

/** The practice calendar with a square for each day, so that days stay apart in terminals without gaps between lines. */
function calendarRows(profile: PracticeProfile): Row[] {
  return [[dim(profile.monthLabels.trimEnd())], ...profile.rows.map(({ label, cells }): Row => [
    dim(label), ...cells.map(({ symbol, color, wellAboveGoal }): EntrySpan => ({ text: ` ${symbol === "█" ? "■" : symbol}`, color: wellAboveGoal ? STARRED_COLOR : color })),
  ])];
}
const CALENDAR_LEGEND: Row = [
  { text: "■", color: YELLOW_TIER_COLOR }, dim(" below goal  "), { text: "■", color: GREEN_TIER_COLOR }, dim(" goal met  "), { text: "■", color: STARRED_COLOR }, dim(" 1.5× or more"),
];

function knowledgeRows(workbook: WorkbookSummary, width: number): Row[] {
  if (workbook.wordCount === 0) return [[dim("No words yet. Use /add or /import to add some.")]];
  const parts = buildKnowledge(workbook, width);
  return [
    [dim("How well you know them")],
    parts.map(({ cells, color }) => ({ text: "█".repeat(cells), color })),
    ...packKnowledge(parts, width).map((line) => line.flatMap((part, index): Row => [{ text: `${index ? "  " : ""}■`, color: part.color }, { text: ` ${knowledgeText(part)}` }])),
  ];
}

function scoreRows(scores: TypeScore[], width: number): Row[] {
  const barWidth = Math.max(0, Math.min(MAX_SCORE_BAR_WIDTH, width - SCORE_LABEL_WIDTH - SCORE_COUNT_WIDTH - PERCENT_WIDTH));
  return [[dim(`Right the first time, last ${SCORE_DAYS} days`)], ...(scores.length ? scores.map(({ type, right, total }): Row => [
    { text: TEST_TYPE_NAMES[type].padEnd(SCORE_LABEL_WIDTH) + `${right} of ${total}`.padEnd(SCORE_COUNT_WIDTH) },
    ...barSpans(progressBar(right, total, barWidth), RIGHT_COLOR), bright(`${Math.round(right / total * 100)}%`.padStart(PERCENT_WIDTH)),
  ]) : [[dim("No tests in that time")]])];
}

function reviewRows(dueCount: number, coming: number[]): Row[] {
  const more = coming.reduce((total, count) => total + count, 0);
  return [[dim("Coming up for review")], [bright(dueCount ? `${dueCount} waiting` : "Nothing waiting"), dim(` · ${more || "no"} more in the next ${coming.length} days`)]];
}

function streakRows({ current, longest }: PracticeProfile["streaks"]): Row[] {
  const line = longest === 0 ? [bright("No practice yet")]
    : current === 0 ? [bright("No practice today or yesterday"), dim(` · longest ${countDays(longest)} in a row`)]
    : [bright(`${countDays(current)} in a row`), dim(current === longest ? " · your longest so far" : ` · longest ${countDays(longest)}`)];
  return [[dim("Days you practiced")], line];
}

/** The line under the title: the workbook's words and today's progress. */
export function profileSummary(workbook: WorkbookSummary): Row {
  const { bar, color } = buildWorkbookProgress(workbook);
  const { wordCount, todayPracticeCount, dailyGoal } = workbook;
  if (dailyGoal === null) return [dim(`${countWords(wordCount)} · today ${todayPracticeCount}`)];
  return [dim(`${countWords(wordCount)} · today ${todayPracticeCount} of ${dailyGoal} `), ...barSpans(bar, color)];
}

function beside(left: Row[], right: Row[], leftWidth: number): Row[] {
  return Array.from({ length: Math.max(left.length, right.length) }, (_, index) => {
    const row = left[index] ?? [];
    return [...row, { text: " ".repeat(Math.max(0, leftWidth - rowWidth(row))) }, COLUMN_GAP, ...(right[index] ?? [])];
  });
}

export type ProfileContent = { workbook: WorkbookSummary; profile: PracticeProfile; scores: TypeScore[]; coming: number[]; today: string };

/** Everything between the summary and the key hints, in at most `maxRows` rows. Parts that do not fit are left out, the least important first, and blank rows come last. */
export function profileRows({ workbook, profile, scores, coming, today }: ProfileContent, { width, leftWidth, rightWidth, showChart }: ProfileLayout, maxRows: number): Row[] {
  const columnWidth = leftWidth || width;
  const knowledge = knowledgeRows(workbook, columnWidth);
  const score = scoreRows(scores, rightWidth);
  const reviews = reviewRows(workbook.dueCount, coming);
  const streak = streakRows(profile.streaks);
  const chart = showChart ? reviewChart(coming, today, columnWidth) : [];
  const calendar = calendarRows(profile);
  const fullCalendar = [...calendar, CALENDAR_LEGEND];
  // The page from top to bottom, where the parts of one block belong together, and the same parts by importance, each with what may stand in for it.
  let blocks: Row[][][], byImportance: Row[][][];
  if (!leftWidth) {
    blocks = [[knowledge], [score], [reviews, chart], [streak, fullCalendar, calendar]];
    byImportance = [[reviews], [streak], [knowledge], [score], [fullCalendar, calendar], [chart]];
  } else if (showChart) {
    const heads = beside(reviews, streak, leftWidth), facts = beside(knowledge, score, leftWidth), graphs = beside(chart, fullCalendar, leftWidth);
    blocks = [[facts], [heads, graphs]];
    byImportance = [[heads], [facts], [graphs]];
  } else {
    const stacked = (gap: Row[]): Row[] => beside([...knowledge, ...gap, ...reviews], score, leftWidth);
    const loose = stacked([[]]);
    const facts = maxRows >= loose.length + streak.length + fullCalendar.length + 2 ? loose : stacked([]); // Where a blank row fits in every other place too.
    blocks = [[facts, reviews], [streak, fullCalendar, calendar]];
    byImportance = [[streak], [facts, reviews], [fullCalendar, calendar]];
  }
  let room = Math.max(0, maxRows);
  const shown = new Set<Row[]>();
  for (const choices of byImportance) {
    const part = choices.find(({ length }) => length > 0 && length <= room);
    if (!part) continue;
    shown.add(part);
    room -= part.length;
  }
  const visible = blocks.map((parts) => parts.filter((part) => shown.has(part))).filter((parts) => parts.length);
  const blank: Row = leftWidth && showChart ? beside([[]], [], leftWidth)[0] : [];
  const blockGaps = visible.length - 1;
  const spaced = room >= blockGaps;
  const partGaps = visible.reduce((total, parts) => total + parts.length - 1, 0);
  const airy = spaced && room - blockGaps >= partGaps;
  return visible.flatMap((parts, index) => [...(index && spaced ? [blank] : []), ...parts.flatMap((part, position) => [...(position && airy ? [blank] : []), ...part])]);
}
