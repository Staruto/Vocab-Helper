import type { EntryRow, MetadataAttribute, WorkbookRow } from "../data/db.js";
import { exampleValues, presetValue } from "./attributes.js";
import { parseCollocations } from "./related-words.js";
import { exampleSentence, highlightWord, type ExampleSentence } from "./styled-text.js";

/** The ways to ask for a word, in the order in which a new word gets them. */
export const TEST_TYPES = ["meaning", "sentence"] as const;
export type TestType = typeof TEST_TYPES[number];
export const TEST_TYPE_NAMES: Record<TestType, string> = { meaning: "Meaning", sentence: "Sentence" };

/** What the tests of a workbook ask: the types that are on, in the order of `TEST_TYPES`, and how many words. */
export type TestSettings = { types: TestType[]; words: number };

/** A word's earlier tests of one type, and whether the last one was right the first time. */
export type TypeHistory = { type: TestType; tests: number; right: boolean };

/** One word of a test, and how the test asks for it. */
export type Question = {
  entry: EntryRow;
  type: TestType;
  /** What a Sentence question can show, beginning with the sentence for the first round. Each retry round shows the next one. */
  sentences: ExampleSentence[];
};

type TestedWorkbook = Pick<WorkbookRow, "metadataAttributes" | "testSettings">;

/** Sentences that have the word and something around it. A word without such an example uses its collocations. */
export function questionSentences(fields: MetadataAttribute[], entry: EntryRow): ExampleSentence[] {
  const canAsk = ({ sentence }: ExampleSentence): boolean => sentence.some(({ highlight }) => highlight) && sentence.some(({ text, highlight }) => !highlight && text.trim());
  const examples = exampleValues(fields, entry).map((value) => exampleSentence(value, entry.vocabulary)).filter(canAsk);
  if (examples.length) return examples;
  return parseCollocations(presetValue(fields, entry, "common_collocations"))
    .map(({ phrase, translation }) => ({ sentence: highlightWord([{ text: phrase, highlight: false }], entry.vocabulary), translation })).filter(canAsk);
}

/** The types that are on and can ask for the word. Every word has a meaning, so that is what is left for one without sentences. */
function possibleTypes({ testSettings }: TestedWorkbook, sentences: ExampleSentence[]): TestType[] {
  const types = testSettings.types.filter((type) => type !== "sentence" || sentences.length > 0);
  return types.length ? types : ["meaning"];
}

/** Whether the word was right in every type that can ask for it, each time counting the last test of that type. */
export function isEveryTypeRight(workbook: TestedWorkbook, entry: EntryRow, history: TypeHistory[]): boolean {
  return possibleTypes(workbook, questionSentences(workbook.metadataAttributes, entry)).every((type) => history.some((past) => past.type === type && past.right));
}

/**
 * How the next test asks for a word. A type that was missed comes back until it is right. After that come the types that the word has not
 * had yet, and then the one it has gone longest without. `history` begins with the type that was asked longest ago.
 */
export function nextQuestion(workbook: TestedWorkbook, entry: EntryRow, history: TypeHistory[]): Question {
  const sentences = questionSentences(workbook.metadataAttributes, entry);
  const types = possibleTypes(workbook, sentences);
  const asked = history.filter((past) => types.includes(past.type));
  const type = asked.find(({ right }) => !right)?.type ?? types.find((item) => !asked.some((past) => past.type === item)) ?? asked[0].type;
  if (type !== "sentence") return { entry, type, sentences: [] };
  const first = (asked.find((past) => past.type === type)?.tests ?? 0) % sentences.length;
  return { entry, type, sentences: [...sentences.slice(first), ...sentences.slice(0, first)] };
}
