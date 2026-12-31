import type { EntryRow, RelatedEntry, WorkbookRow } from "../../data/db.js";
import { presetValue } from "../../domain/attributes.js";
import { vocabularyKey } from "../../domain/import-plan.js";
import { VERB_PAIR_PRESET } from "../../domain/language-presets.js";
import { oppositeDirection, parseCollocations, parseRelatedWord, readsAs, shownReading, type RelatedWord } from "../../domain/related-words.js";
import { parseSimilarWords } from "../../domain/similar-words.js";

/** A related word on an entry's page. `target` is the entry that it opens, if a workbook has it. */
export type RelatedWordRow = RelatedWord & { target: RelatedEntry | null; /** The word that the page is about. */ self: boolean };

type WordEntry = Pick<EntryRow, "vocabulary" | "attributes">;

const sameWord = (left: string, right: string): boolean => vocabularyKey(left) === vocabularyKey(right);

const ownReading = (workbook: WorkbookRow, entry: WordEntry): string => presetValue(workbook.metadataAttributes, entry, "kana");

/** The words that an entry names, to look up with `listRelatedEntries`. */
export function namedWords(workbook: WorkbookRow, entry: WordEntry): string[] {
  return [VERB_PAIR_PRESET.key, "similar_words"].flatMap((key) => parseSimilarWords(presetValue(workbook.metadataAttributes, entry, key)) ?? []).map(({ word }) => word);
}

/**
 * Each named word with its reading, which comes from the word's own entry when the explanation has none. A reading that is given
 * decides which entry of that spelling the word opens; a word whose reading no entry has opens nothing.
 */
function namedWordRows(value: string, own: { vocabulary: string; kana: string }, related: RelatedEntry[]): RelatedWordRow[] {
  return (parseSimilarWords(value) ?? []).map((item) => {
    const parsed = parseRelatedWord(item);
    const self = sameWord(item.word, own.vocabulary) && readsAs(own.kana, parsed.reading);
    const target = self ? null : related.find((other) => sameWord(other.vocabulary, item.word) && readsAs(other.kana, parsed.reading)) ?? null;
    return { ...parsed, reading: parsed.reading || shownReading(item.word, target?.kana ?? ""), target, self };
  });
}

/** The Similar Words, or null when their text does not follow the `{word} (explanation)` format. */
export function similarWordRows(workbook: WorkbookRow, entry: WordEntry, related: RelatedEntry[]): RelatedWordRow[] | null {
  const value = presetValue(workbook.metadataAttributes, entry, "similar_words");
  return value && !parseSimilarWords(value) ? null : namedWordRows(value, { vocabulary: entry.vocabulary, kana: ownReading(workbook, entry) }, related);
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
  const kana = ownReading(workbook, entry);
  const partners = namedWordRows(value, { vocabulary, kana }, related);
  /** What other entries say about this word. */
  const mentions: RelatedWordRow[] = [];
  for (const other of related) {
    const mention = namedWordRows(other.verbPair, other, []).find(({ word, reading }) => sameWord(word, vocabulary) && readsAs(kana, reading));
    if (!mention) continue;
    mentions.push(mention);
    if (partners.some(({ word, reading }) => sameWord(word, other.vocabulary) && readsAs(other.kana, reading))) continue;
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
    word: vocabulary, reading: shownReading(vocabulary, kana), direction, note: "this word",
    usage: phrases.find((phrase) => phrase.includes(vocabulary)) ?? mentions.find((mention) => mention.usage)?.usage ?? "", target: null, self: true,
  }, ...partners];
}
