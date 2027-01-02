import { vocabularyKey } from "./import-plan.js";
import { shownReading } from "./related-words.js";

/** A word that a workbook already has, with what tells it apart from another word with the same spelling. */
export type SavedWord = { entryId: number; workbookId: number; workbookName: string; vocabulary: string; kana: string; meaning: string };
/** Saved words by `vocabularyKey`. Words with one spelling are together, also when their readings make them different words. */
export type SavedWords = ReadonlyMap<string, SavedWord[]>;

export function groupSavedWords(words: SavedWord[]): SavedWords {
  const groups = new Map<string, SavedWord[]>();
  for (const word of words) {
    const key = vocabularyKey(word.vocabulary);
    groups.set(key, [...groups.get(key) ?? [], word]);
  }
  return groups;
}

/** Where a new word is already saved, such as `Already in N5: じゅっぷん, ten minutes; じゅうぶん, enough`. */
export function savedWordNote(words: SavedWord[]): string {
  const places = new Map<number, { name: string; about: string[] }>();
  for (const { workbookId, workbookName, vocabulary, kana, meaning } of words) {
    const place = places.get(workbookId) ?? { name: workbookName, about: [] };
    const about = [shownReading(vocabulary, kana), meaning].filter(Boolean).join(", ");
    places.set(workbookId, { ...place, about: about ? [...place.about, about] : place.about });
  }
  return `Already in ${[...places.values()].map(({ name, about }) => about.length ? `${name}: ${about.join("; ")}` : name).join(" and in ")}`;
}
