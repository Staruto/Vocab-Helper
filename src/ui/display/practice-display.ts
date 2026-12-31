import type { EntryRow, WorkbookRow } from "../../data/db.js";
import { presetValue } from "../../domain/attributes.js";
import { calendarDay, daysBetween, localCalendarDay } from "../../domain/calendar.js";
import { parseCollocations, shownReading } from "../../domain/related-words.js";
import { displayWidth, truncate, wrapSpans } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, SHOWN_TEXT_COLOR, TABLE_LINE_COLOR } from "../theme.js";
import { usableRows } from "../viewport.js";
import { exampleLines, type EntrySpan } from "./entry-rows.js";
import { WORKBOOK_MENU_WIDTH } from "./workbook-display.js";

/** The test pages are centered, like the workbook menu. */
export const QUESTION_WIDTH = WORKBOOK_MENU_WIDTH;
export const RESULTS_WIDTH = 92;

export const RIGHT_COLOR = SHOWN_TEXT_COLOR;
export const WRONG_COLOR = DANGER_COLOR;

const MAX_SEGMENT_WIDTH = 3;

/**
 * A line with one segment per word: right or wrong the first time, being asked, or still to come. In a long test the segments
 * lose their gaps, and then share cells.
 */
export function practiceStrip(answers: ReadonlyArray<boolean | null>, current: number, width: number): EntrySpan[] {
  const count = answers.length;
  const gap = count * 2 - 1 <= width ? " " : "";
  const segment = "━".repeat(gap ? Math.min(MAX_SEGMENT_WIDTH, Math.floor((width + 1) / count) - 1) : 1);
  const segments = Math.min(count, width);
  return Array.from({ length: segments }, (_, index) => {
    const from = Math.floor(index * count / segments);
    const to = Math.floor((index + 1) * count / segments);
    const shared = answers.slice(from, to);
    const color = current >= from && current < to ? ACCENT_COLOR : shared.includes(false) ? WRONG_COLOR : shared.includes(null) ? TABLE_LINE_COLOR : RIGHT_COLOR;
    return { text: `${index ? gap : ""}${segment}`, color };
  });
}

export type QuestionLayout = {
  /** Blank rows above the title. */
  topRows: number;
  /** A short terminal shows the question's number and its kind in one row. */
  compact: boolean;
  /** Blank rows below the title, the progress, and the kind of question, and around the answer line. */
  gaps: { title: number; progress: number; kind: number; beforeAnswer: number; afterAnswer: number };
  promptRows: number;
  answerRows: number;
  hintRows: number;
};

const MIN_FULL_HEIGHT = 20;
const FULL_FIXED_ROWS = 8; // Title, progress line, question number, kind, two rules, answer line, and message.
const PROMPT_ROWS = 3;
const MIN_ANSWER_ROWS = 3; // The word, an example, and its translation.
const MAX_ANSWER_ROWS = 6;
const MAX_TOP_ROWS = 4;

/**
 * Shares out the rows of the question page. The rows of the answer are kept free before there is one, so nothing jumps. The question
 * comes first, then the answer, and blank rows take what is left. A short terminal has one row for the hints, whatever is asked for.
 */
export function questionLayout(terminalRows: number, promptRows: number, wantedHintRows: number): QuestionLayout {
  const compact = terminalRows < MIN_FULL_HEIGHT;
  const hintRows = compact ? 1 : wantedHintRows;
  let left = Math.max(0, usableRows(terminalRows) - FULL_FIXED_ROWS + (compact ? 1 : 0) - hintRows);
  const take = (wanted: number): number => {
    const rows = Math.max(0, Math.min(wanted, left));
    left -= rows;
    return rows;
  };
  const prompt = take(Math.max(1, Math.min(promptRows, left - MIN_ANSWER_ROWS)));
  const answer = take(MIN_ANSWER_ROWS);
  const [title, progress, kind] = [take(1), take(1), take(1)];
  const moreAnswer = take(MAX_ANSWER_ROWS - MIN_ANSWER_ROWS);
  const spare = take(PROMPT_ROWS - prompt);
  const afterAnswer = take(1);
  const beforeAnswer = take(1);
  const moreProgress = take(2);
  return {
    topRows: Math.min(MAX_TOP_ROWS, Math.floor(left / 4)), compact,
    gaps: { title, progress: progress + moreProgress, kind, beforeAnswer, afterAnswer },
    promptRows: prompt + spare, answerRows: answer + moreAnswer, hintRows,
  };
}

/** Cuts lines that do not fit in `maxRows`, and marks the cut. */
function cutLines(lines: EntrySpan[][], maxRows: number, width: number): EntrySpan[][] {
  if (lines.length <= maxRows) return lines;
  const kept = lines.slice(0, maxRows);
  const last = kept.at(-1);
  if (last?.length) {
    const before = last.slice(0, -1).reduce((used, { text }) => used + displayWidth(text), 0);
    const end = last[last.length - 1];
    // The cut mark needs a cell, which may cost the last character.
    kept[maxRows - 1] = [...last.slice(0, -1), { ...end, text: truncate(`${end.text} …`, Math.max(1, width - before)) }];
  }
  return kept;
}

/** The meaning that is asked, in at most `maxRows` lines. They are centered, so none ends with a space. */
export function promptLines(text: string, width: number, maxRows: number): EntrySpan[][] {
  const lines = wrapSpans([{ text, color: "white", bold: true }], width).map((spans) => spans.map((span) => ({ ...span, text: span.text.trimEnd() })));
  return cutLines(lines, maxRows, width);
}

/**
 * What the page shows once the answer is out: the word, a meaning that the question did not show, and an example. A word without example
 * sentences shows its collocations. When rows are short, the meaning goes first.
 */
export function answerLines({ workbook, entry, meaningIndex, width, maxRows }: {
  workbook: Pick<WorkbookRow, "metadataAttributes">; entry: EntryRow; /** The meaning that the question shows. */ meaningIndex: number; width: number; maxRows: number;
}): EntrySpan[][] {
  if (maxRows <= 0) return [];
  const fields = workbook.metadataAttributes;
  const reading = shownReading(entry.vocabulary, presetValue(fields, entry, "kana"));
  const word: EntrySpan[] = [{ text: entry.vocabulary, color: "white", bold: true }, ...(reading ? [{ text: `   ${reading}`, color: AUXILIARY_TEXT_COLOR }] : [])];
  const otherMeaning = [...entry.meanings.slice(meaningIndex + 1), ...entry.meanings.slice(0, meaningIndex)].map((text) => text.trim()).find(Boolean);
  const example = [1, 2, 3, 4, 5].map((number) => presetValue(fields, entry, `example_sentence_${number}`)).find(Boolean);
  const { sentence, translation } = example ? exampleLines(example, entry.vocabulary, width) : { sentence: collocationLines(presetValue(fields, entry, "common_collocations"), width), translation: [] };
  const parts = { meaning: otherMeaning ? wrapSpans([{ text: otherMeaning, color: "white" }], width) : [], sentence, translation };
  const rows = { meaning: Math.min(2, parts.meaning.length), sentence: Math.min(2, sentence.length), translation: Math.min(1, translation.length) };
  for (const part of ["meaning", "meaning", "sentence", "translation", "sentence"] as const) {
    if (1 + rows.meaning + rows.sentence + rows.translation > maxRows && rows[part]) rows[part]--;
  }
  return [word, ...(["meaning", "sentence", "translation"] as const).flatMap((part) => rows[part] ? cutLines(parts[part], rows[part], width) : [])];
}

function collocationLines(value: string, width: number): EntrySpan[][] {
  if (!value) return [];
  return wrapSpans(parseCollocations(value).flatMap(({ phrase }, index) => [
    ...(index ? [{ text: " · ", color: AUXILIARY_TEXT_COLOR }] : []), { text: phrase, color: "white" },
  ]), width);
}

/** When a word comes back, such as "in 7 days". */
export function comesBack(deadline: string | null, today = localCalendarDay()): string {
  const days = deadline ? daysBetween(today, calendarDay(deadline)) : 0;
  return days <= 0 ? "today" : days === 1 ? "tomorrow" : `in ${days} days`;
}

export type ResultsLayout = {
  topRows: number;
  /** Blank rows between the parts of the page: one, or none in a short terminal. */
  gap: number;
  /** Missed words shown at once. */
  viewport: number;
};

const RESULTS_FIXED_ROWS = 8; // Title, score, progress line, today, heading, rule, another test, and key hints.
const RESULTS_GAPS = 4;

export function resultsLayout(terminalRows: number, missedCount: number): ResultsLayout {
  const gap = terminalRows < MIN_FULL_HEIGHT ? 0 : 1;
  const room = Math.max(2, usableRows(terminalRows) - RESULTS_FIXED_ROWS - gap * RESULTS_GAPS);
  if (missedCount > room) return { topRows: 0, gap, viewport: room - 1 }; // One row says that there are more.
  return { topRows: gap ? Math.min(MAX_TOP_ROWS, Math.floor((room - missedCount) / 4)) : 0, gap, viewport: missedCount };
}

/** Below this width, the missed words are listed without their readings. */
const MIN_READING_WIDTH = 60;

/** Columns of the missed words. The meaning takes what the others leave. */
export function missedColumns(words: string[], readings: string[], width: number): { word: number; reading: number; meaning: number; nextTest: number } {
  const widest = (texts: string[]) => Math.max(0, ...texts.map(displayWidth));
  const word = Math.min(Math.max(12, widest(words)) + 2, Math.floor(width * 0.35));
  const reading = width >= MIN_READING_WIDTH && widest(readings) ? Math.min(widest(readings) + 2, Math.floor(width * 0.25)) : 0;
  const nextTest = 11;
  return { word, reading, meaning: Math.max(1, width - 3 - word - reading - 2 - nextTest), nextTest };
}
