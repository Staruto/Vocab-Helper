import { EntryRow, TagType, WorkbookRow } from "../../data/db.js";
import { entryAttributes } from "../../domain/attributes.js";
import { calendarDay } from "../../domain/calendar.js";
import { visibleAssignedTagGroups, VisibleTagGroup } from "../../domain/tag-display.js";
import { starAdvice } from "../../domain/streak.js";
import { parseSimilarWords, SimilarWord } from "../../domain/similar-words.js";
import { parseExampleSentence, StyledTextSpan } from "../../domain/styled-text.js";
import { VERB_PAIR_PRESET } from "../../domain/language-presets.js";

const STAR_ADVICE = { consider: " · consider a star", recommend: " · you know this well, star it" };

export type DetailField = { key: string; value: string; similarWords?: SimilarWord[]; spans?: StyledTextSpan[] };

export function buildReviewFields(savedEntry: Pick<EntryRow, "testCount" | "errorCount" | "tier" | "correctStreak" | "starred" | "reviewSoon" | "lastTested" | "nextTestDeadline"> | null, longerWaits = false): DetailField[] {
  const entry = savedEntry ?? { testCount: 0, errorCount: 0, tier: "gray", correctStreak: 0, starred: false, reviewSoon: false, lastTested: null, nextTestDeadline: null };
  const advice = entry.starred ? null : starAdvice(entry.correctStreak);
  // With longer waits, a well-known word already waits as long as a starred one.
  const adviceText = !advice ? "" : advice === "recommend" && longerWaits ? " · you know this well" : STAR_ADVICE[advice];
  return [
    { key: "Tests", value: String(entry.testCount) },
    { key: "Errors", value: String(entry.errorCount) },
    { key: "In a row", value: `${entry.correctStreak} correct${adviceText}` },
    { key: "Tier", value: `${entry.tier[0].toUpperCase()}${entry.tier.slice(1)}${entry.starred ? " ★" : entry.reviewSoon ? " △" : ""}` },
    { key: "Last tested", value: entry.lastTested ? calendarDay(entry.lastTested) : "Never" },
    { key: "Next deadline", value: entry.nextTestDeadline ? calendarDay(entry.nextTestDeadline) : "—" },
  ];
}

export type DetailSections = {
  meanings: DetailField[];
  attributes: DetailField[];
  tags: VisibleTagGroup[];
};

export function buildDetailSections(workbook: WorkbookRow, entry: Pick<EntryRow, "meanings" | "attributes" | "tags">, tagTypes: TagType[]): DetailSections {
  const meanings = entry.meanings.map((value, index) => ({
    key: workbook.meaningAttributes[index]?.label ?? `Meaning ${index + 1}`,
    value: value.trim() || "—",
  }));
  const attributes = entryAttributes(workbook.metadataAttributes)
    .map((attribute): DetailField => {
      const value = entry.attributes[attribute.key]?.trim() || "—";
      const similarWords = attribute.presetKey === "similar_words" || attribute.presetKey === VERB_PAIR_PRESET.key
        ? parseSimilarWords(value)
        : null;
      const spans = /^example_sentence_[1-5]$/.test(attribute.presetKey ?? "") ? parseExampleSentence(value) : null;
      return { key: attribute.label, value, ...(similarWords ? { similarWords } : {}), ...(spans ? { spans } : {}) };
    });
  return { meanings, attributes, tags: visibleAssignedTagGroups(entry, tagTypes) };
}

export function adjacentEntryId(entries: EntryRow[], currentId: number, direction: "previous" | "next"): number | null {
  const index = entries.findIndex((entry) => entry.id === currentId);
  if (index < 0) return null;
  const adjacent = direction === "previous" ? entries[index - 1] : entries[index + 1];
  return adjacent?.id ?? null;
}

export function detailNavigationLabel(entry: EntryRow | null, direction: "previous" | "next"): string {
  if (!entry) return direction === "previous" ? "←" : "→";
  return direction === "previous" ? `← ${entry.vocabulary}` : `${entry.vocabulary} →`;
}
