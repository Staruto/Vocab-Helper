import type { EntryRow, RelatedEntry, WorkbookRow } from "../../data/db.js";
import { presetValue } from "../../domain/attributes.js";
import { vocabularyKey } from "../../domain/import-plan.js";
import { VERB_PAIR_PRESET } from "../../domain/language-presets.js";
import { oppositeDirection, parseCollocations, parseRelatedWord, shownReading, type RelatedWord } from "../../domain/related-words.js";
import { parseSimilarWords } from "../../domain/similar-words.js";

/** A related word on an entry's page. `target` is the entry that it opens, if a workbook has it. */
export type RelatedWordRow = RelatedWord & { target: RelatedEntry | null; /** The word that the page is about. */ self: boolean };

type WordEntry = Pick<EntryRow, "vocabulary" | "attributes">;

const sameWord = (left: string, right: string): boolean => vocabularyKey(left) === vocabularyKey(right);

/** The words that an entry names, and the entry's own word to find it in other places. Look them up with `listRelatedEntries`. */
export function namedWords(workbook: WorkbookRow, entry: WordEntry): string[] {
  return [entry.vocabulary, ...[VERB_PAIR_PRESET.key, "similar_words"].flatMap((key) => parseSimilarWords(presetValue(workbook.metadataAttributes, entry, key)) ?? []).map(({ word }) => word)];
}

/** Each named word with its reading, which comes from the word's own entry when the explanation has none. */
function namedWordRows(value: string, vocabulary: string, related: RelatedEntry[]): RelatedWordRow[] {
  return (parseSimilarWords(value) ?? []).map((item) => {
    const parsed = parseRelatedWord(item);
    const self = sameWord(item.word, vocabulary);
    const target = self ? null : related.find((other) => sameWord(other.vocabulary, item.word)) ?? null;
    return { ...parsed, reading: parsed.reading || shownReading(item.word, target?.kana ?? ""), target, self };
  });
}

/** The Similar Words, or null when their text does not follow the `{word} (explanation)` format. */
export function similarWordRows(workbook: WorkbookRow, entry: WordEntry, related: RelatedEntry[]): RelatedWordRow[] | null {
  const value = presetValue(workbook.metadataAttributes, entry, "similar_words");
  return value && !parseSimilarWords(value) ? null : namedWordRows(value, entry.vocabulary, related);
}

/** The other entries of the same word, each named by its workbook. The reading is only given where it differs, as for 十分. */
export function sameWordRows(workbook: WorkbookRow, entry: WordEntry, related: RelatedEntry[]): RelatedWordRow[] {
  const reading = shownReading(entry.vocabulary, presetValue(workbook.metadataAttributes, entry, "kana"));
  return related.filter((other) => sameWord(other.vocabulary, entry.vocabulary)).map((other) => {
    const otherReading = shownReading(other.vocabulary, other.kana);
    return { word: other.workbookName, reading: otherReading === reading ? "" : otherReading, direction: "", note: other.meaning, usage: "", target: other, self: false };
  });
}

/**
 * The entry's own word followed by the verbs it is paired with. A verb that names this one belongs to the pair even when this entry
 * does not name it back. Null when the text does not follow the `{word} (explanation)` format.
 */
export function verbPairRows(workbook: WorkbookRow, entry: WordEntry, related: RelatedEntry[]): RelatedWordRow[] | null {
  if (!workbook.metadataAttributes.some((field) => field.presetKey === VERB_PAIR_PRESET.key && field.active !== false)) return [];
  const value = presetValue(workbook.metadataAttributes, entry, VERB_PAIR_PRESET.key);
  if (value && !parseSimilarWords(value)) return null;
  const { vocabulary } = entry;
  const partners = namedWordRows(value, vocabulary, related);
  /** What other entries say about this word. */
  const mentions: RelatedWordRow[] = [];
  for (const other of related) {
    const mention = namedWordRows(other.verbPair, other.vocabulary, []).find(({ word }) => sameWord(word, vocabulary));
    if (!mention) continue;
    mentions.push(mention);
    if (partners.some(({ word }) => sameWord(word, other.vocabulary))) continue;
    // A partner can have an entry under another spelling, such as なくす for 無くす.
    const respelled = partners.find((partner) => !partner.target && !partner.self && partner.reading && shownReading(partner.reading, other.kana || other.vocabulary) === "");
    if (respelled) { respelled.target = other; continue; }
    partners.push({
      word: other.vocabulary, reading: shownReading(other.vocabulary, other.kana), direction: oppositeDirection(mention.direction),
      note: other.meaning, usage: parseCollocations(other.collocations)[0]?.phrase ?? "", target: other, self: false,
    });
  }
  if (!partners.length || partners.some(({ self }) => self)) return partners;
  const direction = mentions.find((mention) => mention.direction)?.direction || oppositeDirection(partners[0].direction);
  const phrases = parseCollocations(presetValue(workbook.metadataAttributes, entry, "common_collocations")).map(({ phrase }) => phrase);
  return [{
    word: vocabulary, reading: shownReading(vocabulary, presetValue(workbook.metadataAttributes, entry, "kana")), direction, note: "this word",
    usage: phrases.find((phrase) => phrase.includes(vocabulary)) ?? mentions.find((mention) => mention.usage)?.usage ?? "", target: null, self: true,
  }, ...partners];
}
