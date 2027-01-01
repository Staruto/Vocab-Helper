import type { EntryRow, WorkbookRow } from "../data/db.js";
import { presetValue } from "./attributes.js";
import { vocabularyKey } from "./import-plan.js";
import { inflectedReadings, kanaKey, soundsLike } from "./related-words.js";
import type { SavedWords } from "./saved-words.js";
import { parseSimilarWords } from "./similar-words.js";
import type { StyledTextSpan } from "./styled-text.js";

export type AnswerCheck = {
  right: boolean;
  /** Why an answer is no mistake, although it is not the word. The question is asked again then. */
  notCounted?: string;
};

/** The single meanings of a text such as `to choose; to pick (a person)`. */
function singleMeanings(text: string): string[] {
  return text.toLowerCase().replace(/\([^)]*\)|（[^）]*）/g, "").split(/[;,/、，；／]/).map((meaning) => meaning.trim().replace(/^(?:to|an?|the) /, "")).filter(Boolean);
}

/** Whether two texts have a single meaning in common. */
export function sharesMeaning(left: string, right: string): boolean {
  const meanings = singleMeanings(right);
  return singleMeanings(left).some((meaning) => meanings.includes(meaning));
}

const lower = (text: string): string => text.normalize("NFC").toLowerCase();

/** The word as a sentence has it, and the text after it. */
function wordInSentence(sentence: StyledTextSpan[]): { form: string; after: string } {
  const start = sentence.findIndex(({ highlight }) => highlight);
  return { form: sentence[start].text, after: sentence.slice(start + 1).map(({ text }) => text).join("") };
}

/** Whether an answer is a form of the word, or goes on as the sentence does, such as 建って for 建っ. */
function continues(answer: string, form: string, after: string): boolean {
  return answer.startsWith(form) && `${form}${after}`.startsWith(answer);
}

function fitsSentence(answer: string, sentence: StyledTextSpan[]): boolean {
  const { form, after } = wordInSentence(sentence);
  const forms = [...new Set(sentence.filter(({ highlight }) => highlight).map(({ text }) => lower(text)))];
  if (forms.length > 1) return lower(answer).replace(/\s/g, "") === forms.join("").replace(/\s/g, ""); // Such as see … off.
  return continues(lower(answer), lower(form), lower(after));
}

/** Whether an answer has the word in kana, as it is saved or as the sentence has it. */
function isReading(answer: string, word: string, kana: string, sentence: StyledTextSpan[] | null): boolean {
  if (soundsLike(kana, answer)) return true;
  if (!sentence) return false;
  const { form, after } = wordInSentence(sentence);
  return inflectedReadings(word, kana, form).some((reading) => continues(kanaKey(answer), reading, kanaKey(after)));
}

/** Checks an answer to a question about a word. `sentence` is the one that it was asked with, or null when it was asked with its meaning. */
export function checkAnswer(input: string, { entry, sentence, workbook, savedWords }: {
  entry: EntryRow; sentence: StyledTextSpan[] | null; workbook: Pick<WorkbookRow, "metadataAttributes" | "meaningAttributes" | "vocabularyLanguageCode">; savedWords: SavedWords;
}): AnswerCheck {
  const fields = workbook.metadataAttributes;
  const answer = input.trim();
  if (answer === entry.vocabulary || (answer && sentence && fitsSentence(answer, sentence))) return { right: true };
  const kana = presetValue(fields, entry, "kana");
  if (isReading(answer, entry.vocabulary, kana, sentence)) return { right: false, notCounted: "That is how it is read. Write the word itself." };
  const saved = savedWords.get(vocabularyKey(answer)) ?? [];
  if (saved.some((word) => soundsLike(kana || entry.vocabulary, word.kana))) return { right: false, notCounted: `${answer} sounds the same, but it is another word.` };
  const similar = parseSimilarWords(presetValue(fields, entry, "similar_words")) ?? [];
  // A meaning in the language of the word explains it. Two explanations can have a part in common by chance, such as "as a verb".
  const explained = workbook.vocabularyLanguageCode !== null && workbook.meaningAttributes.at(0)?.languageCode === workbook.vocabularyLanguageCode;
  if (similar.some(({ word }) => vocabularyKey(word) === vocabularyKey(answer)) || (!explained && saved.some(({ meaning }) => sharesMeaning(meaning, entry.meaning)))) {
    return { right: false, notCounted: `${answer} is close, but it is another word. Try again.` };
  }
  return { right: false };
}
