import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository, type EntryRow, type WorkbookRow } from "../../src/data/db.js";
import { isEveryTypeRight, planQuestions, questionSentences, typeResults, type Question, type TestedWord, type TestType, type TypeHistory } from "../../src/domain/questions.js";
import { presetAttributes } from "../support/questions.js";

const nextQuestion = (workbook: WorkbookRow, entry: EntryRow, history: TypeHistory[], types?: TestType[]): Question => planQuestions(workbook, [{ entry, history }], types)[0];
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

test("a missed type comes back first, then types the word has not had, then the one it has gone longest without", () => {
  withWord({ example_sentence_1: "ドアが{閉まっ}た。" }, (workbook, entry) => {
    const next = (...history: TypeHistory[]) => nextQuestion(workbook, entry, history).type;
    assert.equal(next(), "meaning");
    assert.equal(next(past("meaning", 1, false)), "meaning");
    assert.equal(next(past("meaning", 2, true)), "sentence");
    assert.equal(next(past("meaning", 2, true), past("sentence", 1, true)), "meaning");
    assert.equal(next(past("sentence", 1, true), past("meaning", 3, true)), "sentence");
    assert.equal(next(past("meaning", 2, true), past("sentence", 1, false)), "sentence");
  });
});

test("a type that is off or has nothing for the word is left out, and the meaning steps in when none is left", () => {
  const only = (workbook: WorkbookRow, ...types: TestType[]): WorkbookRow => ({ ...workbook, testSettings: { ...workbook.testSettings, types } });
  withWord({ example_sentence_1: "ドアが{閉まっ}た。" }, (workbook, entry) => {
    assert.equal(nextQuestion(only(workbook, "meaning"), entry, [past("sentence", 1, false), past("meaning", 1, true)]).type, "meaning");
    assert.equal(nextQuestion(only(workbook, "sentence"), entry, []).type, "sentence");
    // Only the types that are on count, each with its last test.
    assert.equal(isEveryTypeRight(workbook, entry, [past("meaning", 5, true)]), false);
    assert.equal(isEveryTypeRight(workbook, entry, [past("meaning", 5, true), past("sentence", 2, false)]), false);
    assert.equal(isEveryTypeRight(workbook, entry, [past("meaning", 5, true), past("sentence", 1, true)]), true);
    assert.equal(isEveryTypeRight(only(workbook, "meaning"), entry, [past("sentence", 1, false), past("meaning", 5, true)]), true);
  });
  withWord({}, (workbook, entry) => {
    for (const settings of [workbook, only(workbook, "sentence")]) {
      assert.deepEqual(nextQuestion(settings, entry, [past("meaning", 1, true)]), { entry, type: "meaning", sentences: [], openTypes: [] });
      assert.equal(isEveryTypeRight(settings, entry, [past("meaning", 5, true)]), true);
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

test("a test can use fewer types than Settings, which decide what still keeps a word from the longest wait", () => {
  withWord({ example_sentence_1: "ドアが{閉まっ}た。" }, (workbook, entry) => {
    const ask = (types: TestType[] | undefined, ...history: TypeHistory[]) => { const { type, openTypes } = nextQuestion(workbook, entry, history, types); return [type, openTypes]; };
    assert.deepEqual(ask(["meaning"], past("meaning", 4, true)), ["meaning", ["sentence"]]);
    assert.deepEqual(ask(["meaning"], past("sentence", 1, false), past("meaning", 4, true)), ["meaning", ["sentence"]]);
    assert.deepEqual(ask(["meaning"], past("sentence", 1, true), past("meaning", 4, true)), ["meaning", []]);
    assert.deepEqual(ask(undefined, past("meaning", 4, true)), ["sentence", ["sentence"]]);
    assert.deepEqual(ask(undefined), ["meaning", ["meaning", "sentence"]]);
  });
});

test("every Sentence test of a word begins with another of its sentences", () => {
  withWord({ example_sentence_1: "一つ閉まる", example_sentence_2: "二つ閉まる", example_sentence_3: "三つ閉まる" }, (workbook, entry) => {
    const sentences = (tests: number) => nextQuestion(workbook, entry, [past("meaning", 9, true), ...(tests ? [past("sentence", tests, false)] : [])]).sentences.map(({ sentence }) => sentence[0].text);
    assert.deepEqual(sentences(0), ["一つ", "二つ", "三つ"]);
    assert.deepEqual(sentences(1), ["二つ", "三つ", "一つ"]);
    assert.deepEqual(sentences(5), ["三つ", "一つ", "二つ"]);
  });
});

test("a word that could get several types gets the one with the fewest questions in the test", () => {
  const types: TestType[] = ["meaning", "sentence", "listening"];
  const repository = new VocabularyRepository(":memory:");
  try {
    const { id } = repository.createWorkbook("N4", "日本語", "JP");
    const add = (count: number, hasSentence: boolean, ...history: TypeHistory[]): TestedWord[] => Array.from({ length: count }, () => {
      const workbook = repository.getWorkbook(id)!, vocabulary = `単語${workbook.wordCount}`;
      return { entry: repository.addEntry(id, vocabulary, "word", undefined, presetAttributes(workbook, hasSentence ? { example_sentence_1: `これは${vocabulary}です。` } : {})), history };
    });
    const count = (words: TestedWord[]) => types.map((type) => planQuestions(repository.getWorkbook(id)!, words, types).filter((question) => question.type === type).length);
    const open = add(9, true, past("meaning", 1, true));
    assert.deepEqual(count(open), [0, 5, 4]);
    assert.deepEqual(count([...open, ...add(3, true, past("meaning", 1, true), past("listening", 1, false))]), [0, 6, 6]); // These come back to Listening, which the others make up for.
    assert.deepEqual(count([...open, ...add(3, false, past("meaning", 1, true))]), [0, 6, 6]); // Without a sentence, only Listening is left.
    assert.deepEqual(count(add(4, true)), [4, 0, 0]); // New words always start with their meaning.
  } finally { repository.close(); }
});

test("only Japanese words can be heard, and only when there are enough other meanings", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const type = (languageCode: string, words: number): TestType => {
      const { id } = repository.createWorkbook(`${languageCode} ${words}`, "Words", languageCode);
      const entries = Array.from({ length: words }, (_, index) => repository.addEntry(id, `word${index}`, `meaning${index}`));
      return nextQuestion(repository.getWorkbook(id)!, entries[0], [past("meaning", 1, true)], ["meaning", "listening"]).type;
    };
    assert.deepEqual([type("JP", 4), type("JP", 3), type("EN", 4)], ["listening", "meaning", "meaning"]);
  } finally { repository.close(); }
});
