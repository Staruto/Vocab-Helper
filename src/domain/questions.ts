import type { EntryRow, MetadataAttribute, WorkbookRow } from "../data/db.js";
import { exampleValues, presetValue } from "./attributes.js";
import { parseCollocations } from "./related-words.js";
import { exampleSentence, highlightWord, type ExampleSentence } from "./styled-text.js";

/** The ways to ask for a word, in the order in which a new word gets them. */
export const TEST_TYPES = ["meaning", "sentence", "listening"] as const;
export type TestType = typeof TEST_TYPES[number];
export const TEST_TYPE_NAMES: Record<TestType, string> = { meaning: "Meaning", sentence: "Sentence", listening: "Listening" };
/** What a type asks for, in a few words and in full. */
export const TEST_TYPE_TASKS: Record<TestType, string> = {
  meaning: "see the meaning, write the word",
  sentence: "fill the blank in an example sentence",
  listening: "hear the word, choose its meaning",
};
export const TEST_TYPE_DETAILS: Record<TestType, string> = {
  meaning: "See the meaning, write the word.",
  sentence: "Fill the blank in an example sentence. Words without one use a collocation.",
  listening: "Hear the word, choose its meaning out of four. This needs a voice from Text-to-speech.",
};

/** What the tests of a workbook ask: the types that are on, in the order of `TEST_TYPES`, and how many words. */
export type TestSettings = { types: TestType[]; words: number };

/** A word's earlier tests of one type, and whether the last one was right the first time. */
export type TypeHistory = { type: TestType; tests: number; right: boolean };

/** How the last test of a type went, or null for a type that the word has not had yet. */
export type TypeResult = { type: TestType; right: boolean | null };

/** How many questions of a type were right the first time. */
export type TypeScore = { type: TestType; right: number; total: number };

/** One word of a test, and how the test asks for it. */
export type Question = {
  entry: EntryRow;
  type: TestType;
  /** What a Sentence question can show, beginning with the sentence for the first round. Each retry round shows the next one. */
  sentences: ExampleSentence[];
  /** Types that are on in Settings and that the word was not right in yet, which can include this one. They keep it from the longest wait. */
  openTypes: TestType[];
};

type TestedWorkbook = Pick<WorkbookRow, "metadataAttributes" | "testSettings" | "vocabularyLanguageCode" | "wordCount">;

/** Listening takes its wrong meanings from other words. */
const MIN_LISTENING_WORDS = 4;

/** The types that a workbook can use. The app can only read Japanese words aloud. */
export function workbookTestTypes({ vocabularyLanguageCode }: Pick<WorkbookRow, "vocabularyLanguageCode">): TestType[] {
  return TEST_TYPES.filter((type) => type !== "listening" || vocabularyLanguageCode === "JP");
}

/** Sentences that have the word and something around it. A word without such an example uses its collocations. */
export function questionSentences(fields: MetadataAttribute[], entry: EntryRow): ExampleSentence[] {
  const canAsk = ({ sentence }: ExampleSentence): boolean => sentence.some(({ highlight }) => highlight) && sentence.some(({ text, highlight }) => !highlight && text.trim());
  const examples = exampleValues(fields, entry).map((value) => exampleSentence(value, entry.vocabulary)).filter(canAsk);
  if (examples.length) return examples;
  return parseCollocations(presetValue(fields, entry, "common_collocations"))
    .map(({ phrase, translation }) => ({ sentence: highlightWord([{ text: phrase, highlight: false }], entry.vocabulary), translation })).filter(canAsk);
}

/** The types that can ask for the word. Every word has a meaning, so that is what is left when no other type can. */
function possibleTypes(workbook: TestedWorkbook, types: TestType[], sentences: ExampleSentence[]): TestType[] {
  const possible = workbookTestTypes(workbook).filter((type) => types.includes(type) && (type !== "sentence" || sentences.length > 0) && (type !== "listening" || workbook.wordCount >= MIN_LISTENING_WORDS));
  return possible.length ? possible : ["meaning"];
}

function lastResults(workbook: TestedWorkbook, sentences: ExampleSentence[], history: TypeHistory[]): TypeResult[] {
  return possibleTypes(workbook, workbook.testSettings.types, sentences).map((type) => ({ type, right: history.find((past) => past.type === type)?.right ?? null }));
}

/** The last result of each type that is on in Settings and can ask for the word. */
export function typeResults(workbook: TestedWorkbook, entry: EntryRow, history: TypeHistory[]): TypeResult[] {
  return lastResults(workbook, questionSentences(workbook.metadataAttributes, entry), history);
}

/** Whether the word was right in every type that is on in Settings and can ask for it. */
export function isEveryTypeRight(workbook: TestedWorkbook, entry: EntryRow, history: TypeHistory[]): boolean {
  return typeResults(workbook, entry, history).every(({ right }) => right);
}

/** A word of a test, with its earlier tests, beginning with the type that was asked longest ago. */
export type TestedWord = { entry: EntryRow; history: TypeHistory[] };

/**
 * The types that the next test of a word can use. A type that was missed comes back until it is right. After that come the types that the
 * word has not had yet, which can be several, and then the one it has gone longest without. A new word starts with its meaning.
 */
function nextTypes(possible: TestType[], history: TypeHistory[]): TestType[] {
  const asked = history.filter((past) => possible.includes(past.type));
  const missed = asked.find(({ right }) => !right);
  if (missed) return [missed.type];
  const open = possible.filter((type) => !asked.some((past) => past.type === type));
  if (!open.length) return [asked[0].type];
  return !asked.length && open.includes("meaning") ? ["meaning"] : open;
}

/**
 * One question for each word of a test. A word that could get several types gets the one with the fewest questions in this test, so that the
 * types stay mixed. `types` are the ones that this test uses, which can be others than those in Settings.
 */
export function planQuestions(workbook: TestedWorkbook, words: TestedWord[], types: TestType[] = workbook.testSettings.types): Question[] {
  const plans = words.map(({ entry, history }) => {
    const sentences = questionSentences(workbook.metadataAttributes, entry);
    return { entry, history, sentences, next: nextTypes(possibleTypes(workbook, types, sentences), history) };
  });
  const counts = new Map(TEST_TYPES.map((type) => [type, plans.filter(({ next }) => next.length === 1 && next[0] === type).length]));
  return plans.map(({ entry, history, sentences, next }) => {
    const type = next.reduce((fewest, other) => counts.get(other)! < counts.get(fewest)! ? other : fewest);
    if (next.length > 1) counts.set(type, counts.get(type)! + 1);
    const first = (history.find((past) => past.type === type)?.tests ?? 0) % sentences.length;
    return {
      entry, type, sentences: type === "sentence" ? [...sentences.slice(first), ...sentences.slice(0, first)] : [],
      openTypes: lastResults(workbook, sentences, history).filter(({ right }) => !right).map((result) => result.type),
    };
  });
}
