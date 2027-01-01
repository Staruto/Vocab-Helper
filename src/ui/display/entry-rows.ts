import type { EntryRow, RelatedEntry, TagType, WorkbookRow } from "../../data/db.js";
import { entryAttributes } from "../../domain/attributes.js";
import { calendarDay, daysBetween, localCalendarDay, shortDay } from "../../domain/calendar.js";
import { VERB_PAIR_PRESET } from "../../domain/language-presets.js";
import { TEST_TYPE_NAMES, type TypeResult } from "../../domain/questions.js";
import { parseCollocations, shownReading, type Collocation } from "../../domain/related-words.js";
import { exampleSentence } from "../../domain/styled-text.js";
import { visibleAssignedTagGroups } from "../../domain/tag-display.js";
import { displayWidth, padLine, truncate, wrapSpans } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, DANGER_COLOR, HIGHLIGHT_COLOR, SHOWN_TEXT_COLOR, TAG_BADGE_COLOR, tierColor } from "../theme.js";
import { starAdviceText } from "./detail-display.js";
import { similarWordRows, verbPairRows, type RelatedWordRow } from "./related-word-rows.js";

/** Styled text on an entry's page. `link` is the position of the entry that it opens in `EntryPage.links`. */
export type EntrySpan = { text: string; color?: string; background?: string; bold?: boolean; italic?: boolean; link?: number };
export type EntryPage = { rows: EntrySpan[][]; links: RelatedEntry[] };

const TEXT_COLOR = "white";
const LABEL_GAP = 3;
const COLUMN_GAP = 2;
/** Columns that an explanation needs beside its word or phrase. With less room it follows the word, or goes below the phrase. */
const MIN_NOTE_WIDTH = 20;

const gray = (text: string): EntrySpan => ({ text, color: AUXILIARY_TEXT_COLOR });
const plain = (text: string): EntrySpan => ({ text, color: TEXT_COLOR });
const space = (width: number): EntrySpan => plain(" ".repeat(Math.max(0, width)));
const spansWidth = (spans: EntrySpan[]): number => spans.reduce((width, { text }) => width + displayWidth(text), 0);
const widest = (texts: string[]): number => Math.max(0, ...texts.map(displayWidth));

/** The lines of an example sentence, with its word in color, and those of its translation. */
export function exampleLines(value: string, vocabulary: string, width: number): { sentence: EntrySpan[][]; translation: EntrySpan[][] } {
  const { sentence, translation } = exampleSentence(value, vocabulary);
  const styled = sentence.map(({ text, highlight, translation: aside }): EntrySpan => aside ? { ...gray(text), italic: true } : highlight ? { text, color: HIGHLIGHT_COLOR, bold: true } : plain(text));
  return { sentence: wrapSpans(styled, width), translation: translation ? wrapSpans([{ ...gray(translation), italic: true }], width) : [] };
}

/** Example numbers are the keys that play them, so they do not close up over an empty field. */
function exampleRows(examples: Array<{ number: string; value: string }>, vocabulary: string, width: number): EntrySpan[][] {
  return examples.flatMap(({ number, value }) => {
    const { sentence, translation } = exampleLines(value, vocabulary, width - LABEL_GAP);
    return [
      ...sentence.map((line, index) => [gray(padLine(index ? "" : number, LABEL_GAP)), ...line]),
      ...translation.map((line) => [space(LABEL_GAP), ...line]),
    ];
  });
}

/** One collocation per row, with the translations lined up beside them. */
function collocationRows(collocations: Collocation[], width: number): EntrySpan[][] {
  const phraseWidth = widest(collocations.map(({ phrase }) => phrase)) + LABEL_GAP;
  const beside = width - phraseWidth >= MIN_NOTE_WIDTH;
  const indent = beside ? phraseWidth : LABEL_GAP;
  return collocations.flatMap(({ phrase, translation }) => {
    const translated = translation ? wrapSpans([{ ...gray(translation), italic: true }], width - indent) : [];
    if (!beside) return [...wrapSpans([plain(phrase)], width), ...translated.map((line) => [space(indent), ...line])];
    return translation ? translated.map((line, index) => [plain(padLine(index ? "" : phrase, indent)), ...line]) : [[plain(phrase)]];
  });
}

/** Related words in columns: direction, word, reading, explanation, and usage. */
function relatedRows(words: RelatedWordRow[], width: number, links: RelatedEntry[]): EntrySpan[][] {
  const directionWidth = words.some(({ direction }) => direction) ? 2 + COLUMN_GAP : 0;
  const wordWidth = widest(words.map(({ word }) => word)) + COLUMN_GAP;
  const readingWidth = words.some(({ reading }) => reading) ? widest(words.map(({ reading }) => reading)) + COLUMN_GAP : 0;
  const noteWidth = width - directionWidth - wordWidth - readingWidth;
  const longestNote = widest(words.map(({ note }) => note));
  const aligned = longestNote + COLUMN_GAP + widest(words.map(({ usage }) => usage)) <= noteWidth;
  return words.flatMap(({ word, reading, direction, note, usage, target, self }) => {
    const wordSpan: EntrySpan = { text: word, color: self ? TEXT_COLOR : HIGHLIGHT_COLOR, bold: true, ...(target ? { link: links.push(target) - 1 } : {}) };
    const noteSpan = self ? gray(note) : plain(note);
    if (noteWidth < MIN_NOTE_WIDTH) {
      const parts = [...(direction ? [gray(direction)] : []), wordSpan, ...(reading ? [gray(reading)] : []), ...(note ? [noteSpan] : []), ...(usage ? [plain(usage)] : [])];
      return wrapSpans(parts.flatMap((part, index) => index ? [space(COLUMN_GAP), part] : [part]), width);
    }
    const gap = space(note && aligned ? longestNote - displayWidth(note) + COLUMN_GAP : note ? COLUMN_GAP : aligned ? longestNote + COLUMN_GAP : 0);
    const together = [noteSpan, ...(usage ? [gap, plain(usage)] : [])];
    const body = usage && note && spansWidth(together) > noteWidth ? [...wrapSpans([noteSpan], noteWidth), ...wrapSpans([plain(usage)], noteWidth)] : wrapSpans(together, noteWidth);
    return body.map((line, index) => index ? [space(width - noteWidth), ...line] : [
      ...(directionWidth ? [gray(padLine(direction, directionWidth))] : []),
      wordSpan, space(wordWidth - displayWidth(word)),
      ...(readingWidth ? [gray(padLine(reading, readingWidth))] : []),
      ...line,
    ]);
  });
}

type ReviewEntry = Pick<EntryRow, "tier" | "starred" | "reviewSoon" | "correctStreak" | "lastTested" | "nextTestDeadline">;

/** The learning record in one line: how well the word is known, when it comes back, and the streak behind it. */
export function reviewSpans(entry: ReviewEntry, longerWaits: boolean, today = localCalendarDay()): EntrySpan[] {
  const tier = entry.tier === "gray" ? "New" : `${entry.tier[0].toUpperCase()}${entry.tier.slice(1)}`;
  const tierSpan: EntrySpan = { text: `${tier}${entry.starred ? " ★" : entry.reviewSoon ? " △" : ""}`, color: tierColor(entry) };
  if (!entry.lastTested) return [tierSpan, plain(" · not tested yet")];
  // The year is only worth its room when the month alone could mean another one.
  const dayText = (day: string) => shortDay(day, Math.abs(daysBetween(today, day)) < 180 ? day : today);
  const deadline = entry.nextTestDeadline && calendarDay(entry.nextTestDeadline);
  const days = deadline ? daysBetween(today, deadline) : 0;
  const nextTest = !deadline ? "" : days > 0 ? ` · next test ${dayText(deadline)}, in ${days} ${days === 1 ? "day" : "days"}` : days === 0 ? " · due today" : ` · due since ${dayText(deadline)}`;
  const advice = starAdviceText(entry, longerWaits);
  return [
    tierSpan, plain(nextTest),
    ...(entry.correctStreak > 0 ? [gray(` · ${entry.correctStreak} right in a row`)] : []),
    ...(advice ? [plain(`, ${advice}`)] : []),
    gray(` · last tested ${dayText(calendarDay(entry.lastTested))}`),
  ];
}

/** Whether the word was right the last time that each type asked for it. */
function typeSpans(types: TypeResult[]): EntrySpan[] {
  return types.flatMap(({ type, right }, index) => [
    ...(index ? [gray(" · ")] : []), plain(TEST_TYPE_NAMES[type]),
    right === null ? gray(" not yet") : right ? { text: " ✓", color: SHOWN_TEXT_COLOR } : { text: " ✗", color: DANGER_COLOR },
  ]);
}

/** Everything on an entry's page below its title, one item per terminal row. Empty fields are left out. */
export function buildEntryPage({ workbook, entry, tagTypes, related, types = [], width, today }: {
  workbook: WorkbookRow; entry: EntryRow; tagTypes: TagType[]; related: RelatedEntry[]; /** Shown when there are several. */ types?: TypeResult[]; width: number; today?: string;
}): EntryPage {
  const links: RelatedEntry[] = [];
  const attributes = entryAttributes(workbook.metadataAttributes).map((field) => ({ field, value: entry.attributes[field.key]?.trim() ?? "" }));
  const filled = attributes.filter(({ value }) => value);
  const preset = (key: string) => attributes.find(({ field }) => field.presetKey === key);
  const kana = preset("kana");
  const reading = shownReading(entry.vocabulary, kana?.value ?? "");
  const examples = filled.flatMap(({ field, value }) => {
    const number = /^example_sentence_([1-5])$/.exec(field.presetKey ?? "")?.[1];
    return number ? [{ number, value }] : [];
  });
  const collocations = preset("common_collocations");
  const verbPair = preset(VERB_PAIR_PRESET.key);
  const similarWords = preset("similar_words");
  const pairWords = verbPairRows(workbook, entry, related);
  const similar = similarWordRows(workbook, entry, related);
  const [firstTags, ...otherTags] = visibleAssignedTagGroups(entry, tagTypes);
  const badges = (names: string[]): EntrySpan[] => names.map((name, index) => ({ text: `${index ? " " : ""}[${name}]`, color: TAG_BADGE_COLOR }));

  type Block = { label: string; rows: (contentWidth: number) => EntrySpan[][] };
  const textBlock = (label: string, spans: EntrySpan[]): Block => ({ label, rows: (contentWidth) => wrapSpans(spans, contentWidth) });
  function relatedBlock(attribute: typeof attributes[number] | undefined, words: RelatedWordRow[] | null): Block[] {
    if (!attribute) return [];
    // Text in another format is shown as it was written.
    if (!words) return [textBlock(attribute.field.label, [plain(attribute.value)])];
    return words.length ? [{ label: attribute.field.label, rows: (contentWidth) => relatedRows(words, contentWidth, links) }] : [];
  }
  // Blocks in one group follow each other; an empty row separates the groups.
  const groups: Block[][] = [
    [
      ...(reading ? [textBlock(kana!.field.label, [plain(reading), ...(firstTags ? [space(LABEL_GAP), ...badges(firstTags.tagNames)] : [])])] : firstTags ? [textBlock(firstTags.typeName, badges(firstTags.tagNames))] : []),
      ...otherTags.map((group) => textBlock(group.typeName, badges(group.tagNames))),
    ],
    entry.meanings.flatMap((meaning, index) => meaning.trim()
      ? [textBlock(workbook.meaningAttributes[index]?.label ?? `Meaning ${index + 1}`, [{ ...plain(meaning.trim()), bold: index === 0 }])] : []),
    examples.length ? [{ label: "Examples", rows: (contentWidth: number) => exampleRows(examples, entry.vocabulary, contentWidth) }] : [],
    collocations?.value ? [{ label: collocations.field.label, rows: (contentWidth: number) => collocationRows(parseCollocations(collocations.value), contentWidth) }] : [],
    relatedBlock(verbPair, pairWords),
    relatedBlock(similarWords, similar),
    filled.filter(({ field }) => !field.presetKey).map(({ field, value }) => textBlock(field.label, [plain(value)])),
    [textBlock("Review", reviewSpans(entry, workbook.longerWaits, today)), ...(entry.lastTested && types.length > 1 ? [textBlock("Test types", typeSpans(types))] : [])],
  ].filter((group) => group.length);

  const labelWidth = Math.min(widest(groups.flat().map(({ label }) => label)) + LABEL_GAP, Math.max(1, Math.floor(width * 0.4)));
  const rows = groups.flatMap((group, groupIndex) => [
    ...(groupIndex ? [[]] : []),
    ...group.flatMap(({ label, rows: blockRows }) => blockRows(Math.max(1, width - labelWidth))
      .map((line, index) => [gray(padLine(index ? "" : truncate(label, labelWidth - 1), labelWidth)), ...line])),
  ]);
  return { rows, links };
}
