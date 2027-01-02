import { vocabularyKey } from "./import-plan.js";

/** A picture of a word. Photos name their author, because their license asks for it; drawings of this project have none. */
export type Picture = { language: string; word: string; file: string; title?: string; author?: string; source?: string; license?: string };

/** The picture of a word, or null. Words match as they do in an import. */
export function pictureOf(pictures: readonly Picture[], language: string | null, vocabulary: string): Picture | null {
  const key = vocabularyKey(vocabulary);
  return pictures.find((picture) => picture.language === language && vocabularyKey(picture.word) === key) ?? null;
}
