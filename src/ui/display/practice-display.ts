import type { EntryRow, WorkbookRow } from "../../data/db.js";
import { exampleValues, presetValue } from "../../domain/attributes.js";
import { calendarDay, daysBetween, localCalendarDay } from "../../domain/calendar.js";
import type { ListeningAnswer, MeaningChoice } from "../../domain/listening.js";
import { TEST_TYPES, type Question, type TestType, type TypeScore } from "../../domain/questions.js";
import { parseCollocations, shownReading } from "../../domain/related-words.js";
import type { ExampleSentence } from "../../domain/styled-text.js";
import type { WordProgress } from "../../state/practice-session.js";
import { displayWidth, padLine, truncate, wrapSpans } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, HIGHLIGHT_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, SHOWN_TEXT_COLOR, TABLE_LINE_COLOR, TAG_BADGE_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { usableRows } from "../viewport.js";
import { exampleLines, type EntrySpan } from "./entry-rows.js";

/** The widest that the questions and the results get, in the center of the page. Four long meanings with their words just fit. */
export const TEST_WIDTH = 124;

export const RIGHT_COLOR = SHOWN_TEXT_COLOR;
export const WRONG_COLOR = DANGER_COLOR;
export const CORRECTED_COLOR = YELLOW_TIER_COLOR;

const MAX_SEGMENT_WIDTH = 3;

/**
 * A line with one segment per word: right the first time, corrected in a retry round, still wrong, being asked, or still to come.
 * In a long test the segments lose their gaps, and then share cells. A shared cell shows what is left to do first.
 */
export function practiceStrip(words: ReadonlyArray<WordProgress | null>, current: number, width: number): EntrySpan[] {
  const count = words.length;
  const gap = count * 2 - 1 <= width ? " " : "";
  const segment = "━".repeat(gap ? Math.min(MAX_SEGMENT_WIDTH, Math.floor((width + 1) / count) - 1) : 1);
  const segments = Math.min(count, width);
  return Array.from({ length: segments }, (_, index) => {
    const from = Math.floor(index * count / segments);
    const to = Math.floor((index + 1) * count / segments);
    const shared = words.slice(from, to);
    const color = current >= from && current < to ? ACCENT_COLOR : shared.includes("wrong") ? WRONG_COLOR
      : shared.includes(null) ? TABLE_LINE_COLOR : shared.includes("corrected") ? CORRECTED_COLOR : RIGHT_COLOR;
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
const FULL_FIXED_ROWS = 7; // Title, progress line, question number, kind, two rules, and message.
const PROMPT_ROWS = 3;
const MIN_ANSWER_ROWS = 3; // The word, an example, and its translation.
const USUAL_ANSWER_ROWS = 6;
const MAX_TOP_ROWS = 4;

/**
 * Shares out the rows of the question page. The rows of the answer are kept free before there is one, so nothing jumps. The question
 * comes first, then the answer, and blank rows take what is left. A short terminal has one row for the hints, whatever is asked for.
 * `inputRows` are the rows between the two rules: one to type in, or the meanings to choose from. An answer that needs more than the
 * usual `answerRows` gets them from the free rows at the bottom, so the question stands in the same place for every word.
 */
export function questionLayout(terminalRows: number, promptRows: number, wantedHintRows: number, inputRows = 1, answerRows = USUAL_ANSWER_ROWS): QuestionLayout {
  const compact = terminalRows < MIN_FULL_HEIGHT;
  const hintRows = compact ? 1 : wantedHintRows;
  let left = Math.max(0, usableRows(terminalRows) - FULL_FIXED_ROWS - inputRows + (compact ? 1 : 0) - hintRows);
  const take = (wanted: number): number => {
    const rows = Math.max(0, Math.min(wanted, left));
    left -= rows;
    return rows;
  };
  const prompt = take(Math.max(1, Math.min(promptRows, left - MIN_ANSWER_ROWS)));
  const answer = take(MIN_ANSWER_ROWS);
  const [title, progress, kind] = [take(1), take(1), take(1)];
  const moreAnswer = take(USUAL_ANSWER_ROWS - MIN_ANSWER_ROWS);
  const spare = take(PROMPT_ROWS - prompt);
  const afterAnswer = take(1);
  const beforeAnswer = take(1);
  const moreProgress = take(2);
  const topRows = take(Math.min(MAX_TOP_ROWS, Math.floor(left / 4)));
  const longAnswer = take(answerRows - USUAL_ANSWER_ROWS);
  return {
    topRows, compact,
    gaps: { title, progress: progress + moreProgress, kind, beforeAnswer, afterAnswer },
    promptRows: prompt + spare, answerRows: answer + moreAnswer + longAnswer, hintRows,
  };
}

const MAX_PICTURE_ROWS = 20;
/** With fewer rows a picture is hard to recognize, and the page shows the meaning instead. */
const MIN_PICTURE_ROWS = 8;
/** Columns for each row of a picture of 4:3, because a cell is twice as high as wide. */
const PICTURE_RATIO = 8 / 3;
const PICTURE_PAGE_ROWS = 26; // Everything else on the page, with its blank rows and two rows for a meaning.

/** The room for a picture on the question page, or null when the terminal is too small for one. */
export function pictureSize(terminalRows: number, width: number): { columns: number; rows: number } | null {
  const rows = Math.min(MAX_PICTURE_ROWS, usableRows(terminalRows) - PICTURE_PAGE_ROWS, Math.floor(width / PICTURE_RATIO));
  return rows >= MIN_PICTURE_ROWS ? { columns: Math.ceil(rows * PICTURE_RATIO), rows } : null;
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

/** A question on the page: a meaning with the word's tags, or a sentence with a blank for the word. */
export type QuestionView = {
  workbook: Pick<WorkbookRow, "metadataAttributes" | "meaningAttributes">;
  entry: EntryRow;
  /** The word's tags, short enough for a line. */
  tags: string;
  sentence: ExampleSentence | null;
  /** The position of the meaning on the page, or null while a sentence is there without one. */
  meaningIndex: number | null;
  /** A picture is on the page, so the question needs no meaning. */
  picture?: boolean;
  answerShown: boolean;
  width: number;
};

/** The place of the word in a sentence. Lines do not break inside underscores. */
const BLANK: EntrySpan = { text: "______", color: ACCENT_COLOR, background: SELECTED_ROW_COLOR, bold: true };
/** Rows that each meaning below the answer line keeps when not all of them fit. */
const SHORT_MEANING_ROWS = 2;
/** Rows for the meaning that stands in for a missing translation. */
const MAX_STAND_IN_ROWS = 3;

/** Lines for the middle of the page, where a space at the end would move them to the left. */
function centeredLines(spans: EntrySpan[], maxRows: number, width: number): EntrySpan[][] {
  const lines = wrapSpans(spans, width).map((line) => line.map((span, index) => index < line.length - 1 ? span : { ...span, text: span.text.trimEnd() }));
  return cutLines(lines, Math.max(0, maxRows), width);
}

/** The meaning below a sentence. Next to a translation it is a hint of one line, so that most questions have the same height. */
function sentenceMeaning({ workbook, entry, width }: QuestionView, meaningIndex: number, translation: string): { lines: EntrySpan[][]; maxRows: number } {
  const lines = centeredLines([
    { text: `${workbook.meaningAttributes[meaningIndex]?.label ?? "Meaning"}: `, color: AUXILIARY_TEXT_COLOR }, { text: entry.meanings[meaningIndex]?.trim() || "-", color: "white" },
  ], Infinity, width);
  return { lines, maxRows: translation ? 1 : MAX_STAND_IN_ROWS };
}

function sentenceLines(view: QuestionView, { sentence, translation }: ExampleSentence, maxRows: number): EntrySpan[][] {
  const { meaningIndex, answerShown, width } = view;
  const hint = meaningIndex === null ? null : sentenceMeaning(view, meaningIndex, translation);
  const meaning = hint ? cutLines(hint.lines, Math.max(0, Math.min(hint.maxRows, maxRows - 1)), width) : [];
  const text = centeredLines(sentence.map((span): EntrySpan => {
    if (span.highlight) return answerShown ? { text: span.text, color: HIGHLIGHT_COLOR, bold: true } : BLANK;
    return span.translation ? { text: span.text, color: AUXILIARY_TEXT_COLOR, italic: true } : { text: span.text, color: "white", bold: true };
  }), maxRows - meaning.length, width);
  const translated = translation ? centeredLines([{ text: translation, color: AUXILIARY_TEXT_COLOR, italic: true }], maxRows - meaning.length - text.length, width) : [];
  return [...text, ...translated, ...meaning];
}

/** What the page asks, in at most `maxRows` lines. When rows are short, the tags go before the meaning, and a translation before its sentence. */
export function questionLines(view: QuestionView, maxRows: number): EntrySpan[][] {
  if (view.sentence) return sentenceLines(view, view.sentence, maxRows);
  if (view.picture && view.meaningIndex === null) return [];
  const lines = centeredLines([{ text: view.entry.meanings[view.meaningIndex ?? 0]?.trim() || "-", color: "white", bold: true }], maxRows, view.width);
  return view.tags && lines.length < maxRows ? [...lines, [{ text: view.tags, color: TAG_BADGE_COLOR }]] : lines;
}

/** Rows that a question needs. For a sentence they include its word and its longest meaning, so that nothing moves when these appear. */
export function questionRows(view: QuestionView, maxRows: number): number {
  const views = view.sentence || view.picture ? [view.meaningIndex, ...view.entry.meanings.keys()].flatMap((meaningIndex) => [false, true].map((answerShown) => ({ ...view, meaningIndex, answerShown }))) : [view];
  return Math.max(...views.map((state) => questionLines(state, maxRows).length));
}

/** The word with its reading, and with its tags where they are not on the page yet. */
function wordLine({ workbook, entry }: QuestionView, tags: string): EntrySpan[] {
  const reading = shownReading(entry.vocabulary, presetValue(workbook.metadataAttributes, entry, "kana"));
  return [
    { text: entry.vocabulary, color: "white", bold: true }, ...(reading ? [{ text: `   ${reading}`, color: AUXILIARY_TEXT_COLOR }] : []),
    ...(tags ? [{ text: `   ${tags}`, color: TAG_BADGE_COLOR }] : []),
  ];
}

const SOUND_WAVE = "▁▂▃▅▇▆▃▂▄▆▇▅▃▂▄▅▃▂▁";
/** Rows for the sound of a Listening question and a line below it, and for its meanings with "I don't know". */
export const LISTENING_ROWS = 2;
export const CHOICE_ROWS = 5;

/** The middle of a Listening question: the sound, and the word itself once the answer is out. */
export function listeningLines(view: QuestionView, heard: boolean, maxRows: number): EntrySpan[][] {
  if (view.answerShown) return centeredLines(wordLine(view, view.tags), maxRows, view.width);
  const sound: EntrySpan[][] = [[{ text: SOUND_WAVE, color: heard ? AUXILIARY_TEXT_COLOR : ACCENT_COLOR }], ...(heard ? [] : [[{ text: "listen", color: AUXILIARY_TEXT_COLOR }]])];
  return sound.slice(0, maxRows);
}

const CHOICE_LEAD_WIDTH = 7; // Marker, number, and gap.
const MAX_CHOICE_WORD_WIDTH = 16;
export const VERDICT_WIDTH = 12;

/**
 * The meanings of a Listening question, one in each row, and "I don't know" below them. After the answer, each meaning also shows its word,
 * because these words sound alike. The readings are left out where a meaning needs their room. `right` is an entry.
 */
export function choiceLines(choices: readonly MeaningChoice[], { right, chosen, answerShown, width }: { right: number; chosen: ListeningAnswer | null; answerShown: boolean; width: number }): EntrySpan[][] {
  const lead = (number: number, marked: boolean): string => `${marked ? "  > " : "    "}${number}  `;
  const row = (answer: ListeningAnswer, number: number, text: string, color: string): EntrySpan[] => answer === chosen && !answerShown
    ? [{ text: padLine(lead(number, true) + text, width), color: SELECTED_TEXT_COLOR, background: SELECTED_ROW_COLOR, bold: true }]
    : [{ text: lead(number, false), color: AUXILIARY_TEXT_COLOR }, { text: truncate(text, Math.max(1, width - CHOICE_LEAD_WIDTH)), color }];
  const unknown = row("unknown", 0, "I don't know", AUXILIARY_TEXT_COLOR);
  if (!answerShown) return [...choices.map(({ entryId, meaning }, index) => row(entryId, index + 1, meaning, "white")), unknown];
  const readings = choices.map(({ vocabulary, kana }) => shownReading(vocabulary, kana));
  const widest = (texts: string[]): number => Math.max(...texts.map(displayWidth));
  const columnWidth = (texts: string[]): number => Math.min(MAX_CHOICE_WORD_WIDTH, widest(texts)) + 2;
  const wordWidth = columnWidth(choices.map(({ vocabulary }) => vocabulary));
  const meaningWidth = widest(choices.map(({ meaning }) => meaning)) + 2;
  const room = width - CHOICE_LEAD_WIDTH - wordWidth - VERDICT_WIDTH;
  const readingWidth = readings.some(Boolean) && room - columnWidth(readings) >= meaningWidth ? columnWidth(readings) : 0;
  return [...choices.map(({ entryId, vocabulary, meaning }, index) => {
    const isRight = entryId === right, isChosen = entryId === chosen;
    const word = { color: isRight ? RIGHT_COLOR : isChosen ? WRONG_COLOR : "white", bold: isRight || isChosen };
    const verdict = isChosen ? (isRight ? "Correct!" : "Incorrect!") : !isRight ? "" : chosen === "unknown" ? "Missed" : "Right answer";
    return [
      { text: lead(index + 1, false), color: AUXILIARY_TEXT_COLOR },
      { ...word, text: `${padLine(meaning, Math.max(1, Math.min(meaningWidth, room - readingWidth) - 2))}  ` },
      { ...word, text: padLine(vocabulary, wordWidth) },
      ...(readingWidth ? [{ text: padLine(readings[index], readingWidth), color: AUXILIARY_TEXT_COLOR }] : []),
      { text: verdict, color: isRight && chosen !== "unknown" ? RIGHT_COLOR : WRONG_COLOR, bold: true },
    ];
  }), unknown];
}

/** What gives up rows when the answer does not fit, in this order, and how many rows it keeps. */
const ANSWER_CUTS = [["gap", 0], ["meaning", SHORT_MEANING_ROWS], ["translation", 1], ["sentence", 2], ["meaning", 0], ["sentence", 1], ["translation", 0], ["sentence", 0]] as const;

/**
 * What the page shows once the answer is out. After a meaning: the word, another of its meanings, and an example, or its collocations when it
 * has none. When rows are short, the blank row goes first, and then the meaning. After a sentence: the word with its tags, and the meanings
 * that the page does not show in full.
 */
export function answerLines(view: QuestionView, maxRows: number): EntrySpan[][] {
  const { workbook, entry, tags, sentence, meaningIndex, width } = view;
  if (maxRows <= 0) return [];
  const fields = workbook.metadataAttributes;
  const word = wordLine(view, sentence ? tags : "");
  const hint = sentence && meaningIndex !== null ? sentenceMeaning(view, meaningIndex, sentence.translation) : null;
  const hintIsCut = hint !== null && hint.lines.length > hint.maxRows;
  const others = meaningIndex === null || hintIsCut ? entry.meanings : [...entry.meanings.slice(meaningIndex + 1), ...entry.meanings.slice(0, meaningIndex)];
  const meanings = others.filter((text) => text.trim()).map((text) => wrapSpans([{ text: text.trim(), color: "white" }], width));
  if (sentence) {
    const fits = 1 + meanings.flat().length <= maxRows;
    return [word, ...cutLines((fits ? meanings : meanings.map((lines) => cutLines(lines, SHORT_MEANING_ROWS, width))).flat(), maxRows - 1, width)];
  }
  const example = exampleValues(fields, entry).at(0);
  const parts = {
    meaning: meanings.at(0) ?? [],
    ...(example ? exampleLines(example, entry.vocabulary, width) : { sentence: collocationLines(presetValue(fields, entry, "common_collocations"), width), translation: [] }),
  };
  const rows = { meaning: parts.meaning.length, gap: parts.meaning.length && parts.sentence.length ? 1 : 0, sentence: parts.sentence.length, translation: parts.translation.length };
  let missing = 1 + rows.meaning + rows.gap + rows.sentence + rows.translation - maxRows;
  for (const [part, kept] of ANSWER_CUTS) {
    const cut = Math.max(0, Math.min(missing, rows[part] - kept));
    rows[part] -= cut;
    missing -= cut;
  }
  const shown = (part: "meaning" | "sentence" | "translation"): EntrySpan[][] => rows[part] ? cutLines(parts[part], rows[part], width) : [];
  return [word, ...shown("meaning"), ...(rows.gap ? [[]] : []), ...shown("sentence"), ...shown("translation")];
}

/** Rows that the answer needs for all of its text, whichever meaning is on the page, so that nothing moves when that changes. */
export function answerRows(view: QuestionView): number {
  return Math.max(...[null, ...view.entry.meanings.keys()].map((meaningIndex) => answerLines({ ...view, meaningIndex }, Infinity).length));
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

const WORD_STEP = 5;

/** Why a Review test has no questions, although there are words. */
export const ONLY_NEW_WORDS = "All words here are new. A Learn test asks them.";

/** The next multiple of 5 up or down, but no more words than there are, and never fewer than 5 because of a step. */
export function stepWords(words: number, step: 1 | -1, available: number): number {
  const next = (step > 0 ? Math.floor(words / WORD_STEP) + 1 : Math.ceil(words / WORD_STEP) - 1) * WORD_STEP;
  return Math.min(available, Math.max(Math.min(words, WORD_STEP), next));
}

export type ResultsLayout = {
  topRows: number;
  /** Blank rows between the parts of the page: one, or none in a short terminal. */
  gap: number;
  /** Missed words shown at once. */
  viewport: number;
};

/** How each type went, or nothing when the test had only one. */
export function typeScores(questions: Question[], missed: Question[]): TypeScore[] {
  const count = (list: Question[], type: TestType) => list.filter((question) => question.type === type).length;
  const scores = TEST_TYPES.map((type) => ({ type, right: count(questions, type) - count(missed, type), total: count(questions, type) })).filter(({ total }) => total);
  return scores.length > 1 ? scores : [];
}

const RESULTS_FIXED_ROWS = 8; // Title, score, progress line, today, heading, rule, another test, and key hints.
const RESULTS_GAPS = 4;

/** `scoreRows` are the scores of the types, which stand above today's goal. */
export function resultsLayout(terminalRows: number, missedCount: number, scoreRows = 0): ResultsLayout {
  const gap = terminalRows < MIN_FULL_HEIGHT ? 0 : 1;
  const room = Math.max(2, usableRows(terminalRows) - RESULTS_FIXED_ROWS - scoreRows - gap * (scoreRows ? RESULTS_GAPS + 1 : RESULTS_GAPS));
  if (missedCount > room) return { topRows: 0, gap, viewport: room - 1 }; // One row says that there are more.
  return { topRows: gap ? Math.min(MAX_TOP_ROWS, Math.floor((room - missedCount) / 4)) : 0, gap, viewport: missedCount };
}

/** Below this width, the missed words are listed without their readings. */
const MIN_READING_WIDTH = 60;
/** The type of the question is left out where it would leave the meaning less than this. */
const MIN_MEANING_WIDTH = 8;

/** Columns of the missed words. The meaning takes what the others leave. `types` are empty when the test had only one. */
export function missedColumns(words: string[], readings: string[], types: string[], width: number): { word: number; reading: number; meaning: number; type: number; nextTest: number } {
  const widest = (texts: string[]) => Math.max(0, ...texts.map(displayWidth));
  const word = Math.min(Math.max(12, widest(words)) + 2, Math.floor(width * 0.35));
  const reading = width >= MIN_READING_WIDTH && widest(readings) ? Math.min(widest(readings) + 2, Math.floor(width * 0.25)) : 0;
  const nextTest = 11;
  const free = width - 3 - word - reading - 2 - nextTest;
  const type = widest(types) && free >= MIN_MEANING_WIDTH + widest(types) + 2 ? widest(types) + 2 : 0;
  return { word, reading, meaning: Math.max(1, free - type), type, nextTest };
}
