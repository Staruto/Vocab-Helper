import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository, type EntryRow, type WorkbookRow } from "../../src/data/db.js";
import { newWordsLeft, planQuestions, questionSentences, stepMode, typeResults, wordsForMode, type Question, type TestMode, type TestType, type TypeHistory } from "../../src/domain/questions.js";
import { presetAttributes } from "../support/questions.js";

/** The question that a word gets with these earlier tests. The draw goes from 0 to just under 1. */
const nextQuestion = (workbook: WorkbookRow, entry: EntryRow, history: TypeHistory[], draw: number, types?: TestType[]): Question =>
  planQuestions(workbook, [{ entry: { ...entry, lastTested: history.length ? "2026-10-20" : null }, draw, history }], types)[0];
/** The types that a word can get, for draws from 0 to just under 1. */
const nextTypes = (workbook: WorkbookRow, entry: EntryRow, history: TypeHistory[], types?: TestType[]): TestType[] =>
  [...new Set([0, 0.3, 0.6, 0.9].map((draw) => nextQuestion(workbook, entry, history, draw, types).type))];
const past = (type: TestType, tests: number, right: boolean): TypeHistory => ({ type, tests, right });

function withWord(presets: Record<string, string>, run: (workbook: WorkbookRow, entry: EntryRow) => void): void {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createWorkbook("N4", "日本語", "JP");
    run(workbook, repository.addEntry(workbook.id, "閉まる", "to close", undefined, presetAttributes(workbook, presets)));
  } finally { repository.close(); }
}

test("a sentence can be asked when it has the word and something around it", () => {
  const texts = (workbook: WorkbookRow, entry: EntryRow) => questionSentences(workbook.metadataAttributes, entry)
    .map(({ sentence, translation }) => [sentence.map(({ text, highlight }) => highlight ? `[${text}]` : text).join(""), translation]);
  const common_collocations = "店が閉まる(the shop closes); 閉まる; 閉店の時間; ドアが閉まる";
  withWord({ example_sentence_1: "{閉まり}ます。 (It closes.)", example_sentence_2: "もうすぐ閉店です。", example_sentence_3: "{閉まる}", example_sentence_5: "窓が閉まる。", common_collocations },
    (workbook, entry) => assert.deepEqual(texts(workbook, entry), [["[閉まり]ます。", "It closes."], ["窓が[閉まる]。", ""]]));
  // Collocations step in only for a word without such an example.
  withWord({ example_sentence_1: "もうすぐ閉店です。", common_collocations }, (workbook, entry) => assert.deepEqual(texts(workbook, entry), [["店が[閉まる]", "the shop closes"], ["ドアが[閉まる]", ""]]));
  withWord({}, (workbook, entry) => assert.deepEqual(texts(workbook, entry), []));
});

test("a new word is asked by its meaning, then in the types it has not had yet, then in a missed one, then in the one from longest ago", () => {
  withWord({ example_sentence_1: "ドアが{閉まっ}た。" }, (workbook, entry) => {
    const next = (...history: TypeHistory[]) => nextTypes({ ...workbook, wordCount: 4 }, entry, history, ["meaning", "sentence", "listening"]);
    assert.deepEqual(next(), ["meaning"]);
    for (const right of [true, false]) assert.deepEqual(next(past("meaning", 1, right)), ["sentence", "listening"]); // A missed type waits for these.
    assert.deepEqual(next(past("meaning", 1, true), past("sentence", 1, false)), ["listening"]);

    assert.deepEqual(next(past("meaning", 1, true), past("sentence", 1, false), past("listening", 1, true)), ["sentence"]);
    assert.deepEqual(next(past("sentence", 2, true), past("listening", 1, false), past("meaning", 1, false)), ["listening"]); // Of two missed ones, the one from longer ago.
    assert.deepEqual(next(past("listening", 1, true), past("meaning", 3, true), past("sentence", 2, true)), ["listening"]);
  });
});

test("Learn takes every new word, Review none, and Auto as many as are left of the daily goal", () => {
  const words = [1, 2, 3, 4, 5].map((id) => ({ id, isNew: id <= 3, draw: 0 }));
  const taken = (...rest: [TestMode, number]) => wordsForMode(words, ...rest).map(({ id }) => id);
  assert.deepEqual([taken("learn", 0), taken("review", 9)], [[1, 2, 3, 4, 5], [4, 5]]);
  assert.deepEqual([9, 2, 0].map((left) => taken("auto", left)), [[1, 2, 3, 4, 5], [1, 2, 4, 5], [4, 5]]);
  assert.deepEqual([newWordsLeft(30, 0), newWordsLeft(40, 30), newWordsLeft(30, 45), newWordsLeft(null, 45)], [30, 10, 0, Infinity]);
  assert.deepEqual([stepMode("learn", 1), stepMode("auto", 1), stepMode("learn", -1)], ["review", "learn", "auto"]);
});

test("a type that is off or has nothing for the word is left out, and the meaning steps in when none is left", () => {
  const only = (workbook: WorkbookRow, ...types: TestType[]): WorkbookRow => ({ ...workbook, testSettings: { ...workbook.testSettings, types } });
  withWord({ example_sentence_1: "ドアが{閉まっ}た。" }, (workbook, entry) => {
    const history = [past("sentence", 1, false), past("meaning", 1, true)];
    assert.deepEqual(nextTypes(only(workbook, "meaning"), entry, history), ["meaning"]);
    assert.deepEqual(nextTypes(only(workbook, "sentence"), entry, history), ["sentence"]);
    assert.deepEqual(nextTypes(workbook, entry, history, ["meaning"]), ["meaning"]); // One test can use fewer types than Settings.
  });
  withWord({}, (workbook, entry) => {
    for (const settings of [workbook, only(workbook, "sentence")]) {
      const { type, sentences } = nextQuestion(settings, entry, [past("meaning", 1, true)], 0.9);
      assert.deepEqual([type, sentences], ["meaning", []]);
    }
  });
});

test("the last result of a word is known for each type that can ask for it", () => {
  const results = (workbook: WorkbookRow, entry: EntryRow, ...history: TypeHistory[]) => typeResults(workbook, entry, history).map(({ type, right }) => [type, right]);
  withWord({ example_sentence_1: "ドアが{閉まっ}た。" }, (workbook, entry) => {
    assert.deepEqual(results(workbook, entry), [["meaning", null], ["sentence", null]]);
    assert.deepEqual(results(workbook, entry, past("sentence", 3, false), past("meaning", 1, true)), [["meaning", true], ["sentence", false]]);
  });
  withWord({}, (workbook, entry) => assert.deepEqual(results(workbook, entry, past("meaning", 1, true)), [["meaning", true]]));
});

test("every Sentence test of a word begins with another of its sentences", () => {
  withWord({ example_sentence_1: "一つ閉まる", example_sentence_2: "二つ閉まる", example_sentence_3: "三つ閉まる" }, (workbook, entry) => {
    const sentences = (tests: number) => nextQuestion(workbook, entry, [past("meaning", 9, true), ...(tests ? [past("sentence", tests, false)] : [])], 0, ["sentence"]).sentences.map(({ sentence }) => sentence[0].text);
    assert.deepEqual(sentences(0), ["一つ", "二つ", "三つ"]);
    assert.deepEqual(sentences(1), ["二つ", "三つ", "一つ"]);
    assert.deepEqual(sentences(5), ["三つ", "一つ", "二つ"]);
  });
});

test("only Japanese words can be heard, and only when there are enough other meanings", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const type = (languageCode: string, words: number): TestType => {
      const { id } = repository.createWorkbook(`${languageCode} ${words}`, "Words", languageCode);
      const entries = Array.from({ length: words }, (_, index) => repository.addEntry(id, `word${index}`, `meaning${index}`));
      return nextQuestion(repository.getWorkbook(id)!, entries[0], [past("meaning", 1, true)], 0.9, ["meaning", "listening"]).type;
    };
    assert.deepEqual([type("JP", 4), type("JP", 3), type("EN", 4)], ["listening", "meaning", "meaning"]);
  } finally { repository.close(); }
});
