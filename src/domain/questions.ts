import type { EntryRow, MetadataAttribute, WorkbookRow } from "../data/db.js";
import { exampleValues, presetValue } from "./attributes.js";
import type { Picture } from "./pictures.js";
import { parseCollocations } from "./related-words.js";
import { exampleSentence, highlightWord, type ExampleSentence } from "./styled-text.js";

/** The ways to ask for a word, in the order in which pages list them. */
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
  meaning: "See the meaning, write the word. New words start with this, also when it is off.",
  sentence: "Fill the blank in an example sentence. Words without one use a collocation.",
  listening: "Hear the word, choose its meaning out of four. This needs a voice from Text-to-speech.",
};

/** Which words a test takes: new ones before the others, only those that were tested before, or as many new ones a day as the daily goal. */
export const TEST_MODES = ["learn", "review", "auto"] as const;
export type TestMode = typeof TEST_MODES[number];
export const TEST_MODE_NAMES: Record<TestMode, string> = { learn: "Learn", review: "Review", auto: "Auto" };
/** What a mode asks. */
export const TEST_MODE_DETAILS: Record<TestMode, string> = {
  learn: "New words come first, oldest first. Words to review fill up the rest.",
  review: "Words that you have tested before. New words wait for a Learn test.",
  auto: "As many new words a day as your daily goal, and then only reviews.",
};

/** The mode after this one, or before it. The modes go around. */
export function stepMode(mode: TestMode, step: 1 | -1): TestMode {
  return TEST_MODES[(TEST_MODES.indexOf(mode) + step + TEST_MODES.length) % TEST_MODES.length];
}

/** What the tests of a workbook ask: which words, the types that are on, in the order of `TEST_TYPES`, and how many words. */
export type TestSettings = { mode: TestMode; types: TestType[]; words: number };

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
  /** A Meaning question can start with a picture in place of the meaning. */
  picture?: Picture;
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

/** The last result of each type that is on in Settings and can ask for the word. */
export function typeResults(workbook: TestedWorkbook, entry: EntryRow, history: TypeHistory[]): TypeResult[] {
  return possibleTypes(workbook, workbook.testSettings.types, questionSentences(workbook.metadataAttributes, entry))
    .map((type) => ({ type, right: history.find((past) => past.type === type)?.right ?? null }));
}

/** A word that a test can take. Its `draw`, a random number from 0 up to 1, chooses between several types that it has not had yet. */
export type PracticeWord = { id: number; isNew: boolean; draw: number };

/** How many new words Auto still takes today. Without a daily goal, it takes all of them, like Learn. */
export function newWordsLeft(dailyGoal: number | null, learnedToday: number): number {
  return dailyGoal === null ? Infinity : Math.max(0, dailyGoal - learnedToday);
}

/** The words that a test in this mode can take, in the same order. `newLeft` is the result of `newWordsLeft`. */
export function wordsForMode(words: PracticeWord[], mode: TestMode, newLeft: number): PracticeWord[] {
  const limit = { learn: Infinity, review: 0, auto: newLeft }[mode];
  let taken = 0;
  return words.filter(({ isNew }) => !isNew || taken++ < limit);
}

/** A word of a test, with its draw and its earlier tests, beginning with the type that was asked longest ago. */
export type TestedWord = { entry: EntryRow; draw: number; history: TypeHistory[] };

/**
 * How the next test asks for a word. A new word starts with its meaning, also when Meaning is off. After that come the types that it has not had yet, then a type that
 * was missed, until it is right, and then the one that the word has gone longest without.
 */
function nextType(possible: TestType[], { entry, draw, history }: TestedWord): TestType {
  if (entry.lastTested === null) return "meaning";
  const open = possible.filter((type) => !history.some((past) => past.type === type));
  if (open.length) return open[Math.floor(draw * open.length)];
  const asked = history.filter(({ type }) => possible.includes(type));
  return (asked.find(({ right }) => !right) ?? asked[0]).type;
}

/** One question for each word of a test. `types` are the ones that this test uses, which can be others than those in Settings. */
export function planQuestions(workbook: TestedWorkbook, words: TestedWord[], types: TestType[] = workbook.testSettings.types): Question[] {
  return words.map((word) => {
    const { entry, history } = word, sentences = questionSentences(workbook.metadataAttributes, entry);
    const type = nextType(possibleTypes(workbook, types, sentences), word);
    const first = (history.find((past) => past.type === type)?.tests ?? 0) % sentences.length;
    return { entry, type, sentences: type === "sentence" ? [...sentences.slice(first), ...sentences.slice(0, first)] : [] };
  });
}
