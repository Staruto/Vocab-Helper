import type { EntryRow, WorkbookRow } from "../data/db.js";
import { presetValue } from "./attributes.js";
import { inflectedReadings, kanaKey, soundsLike } from "./related-words.js";
import type { StyledTextSpan } from "./styled-text.js";

export type AnswerCheck = {
  right: boolean;
  /** Why an answer is no mistake, although it is not the word. The question is asked again then. */
  notCounted?: string;
};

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

/**
 * Checks an answer to a question about a word. `sentence` is the one that it was asked with, or null when it was asked with its meaning. Any
 * other word is a mistake, even one that sounds the same or means almost the same.
 */
export function checkAnswer(input: string, { entry, sentence, workbook }: { entry: EntryRow; sentence: StyledTextSpan[] | null; workbook: Pick<WorkbookRow, "metadataAttributes"> }): AnswerCheck {
  const answer = input.trim();
  if (answer === entry.vocabulary || (answer && sentence && fitsSentence(answer, sentence))) return { right: true };
  if (isReading(answer, entry.vocabulary, presetValue(workbook.metadataAttributes, entry, "kana"), sentence)) return { right: false, notCounted: "That is how it is read. Write the word itself." };
  return { right: false };
}
