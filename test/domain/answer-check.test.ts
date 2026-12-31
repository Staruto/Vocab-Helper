import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { checkAnswer, type AnswerCheck } from "../../src/domain/answer-check.js";
import { questionSentences } from "../../src/domain/questions.js";
import { groupSavedWords } from "../../src/domain/saved-words.js";
import { presetAttributes } from "../support/questions.js";

type Word = { name: string; meaning?: string; presets?: Record<string, string> };

/** Checks answers for the first word, with its first sentence or with its meaning. The other words are in another workbook of the same language. */
function withWords([word, ...others]: Word[], run: (check: (answer: string, by?: "meaning") => AnswerCheck) => void, meaningLanguage = "EN"): void {
  const repository = new VocabularyRepository(":memory:");
  try {
    const [workbook, other] = ["N4", "N5"].map((name) => repository.createWorkbook(name, "日本語", "JP", [{ position: 1, label: "Meaning", languageCode: meaningLanguage }]));
    const add = (workbookId: number, { name, meaning = "", presets = {} }: Word) => repository.addEntry(workbookId, name, meaning, [meaning], presetAttributes(workbook, presets));
    const entry = add(workbook.id, word);
    for (const item of others) add(other.id, item);
    const context = { entry, workbook, savedWords: groupSavedWords(repository.listSavedWords(workbook.id)) };
    const { sentence } = questionSentences(workbook.metadataAttributes, entry)[0];
    run((answer, by) => checkAnswer(answer, { ...context, sentence: by === "meaning" ? null : sentence }));
  } finally { repository.close(); }
}

const RIGHT = { right: true };
const WRONG = { right: false };

test("a blank takes the word itself, its form in the sentence, and a longer piece of the sentence", () => {
  withWords([{ name: "建つ", presets: { kana: "たつ", example_sentence_1: "駅前に新しいビルが{建っ}て、町がにぎやかになった。" } }], (check) => {
    for (const answer of ["建つ", " 建つ ", "建っ", "建って", "建って、町が"]) assert.deepEqual(check(answer), RIGHT, answer);
    for (const answer of ["", "建", "建った", "建てる", "て", "ビルが建って"]) assert.deepEqual(check(answer), WRONG, answer);
    assert.deepEqual(check("建って", "meaning"), WRONG);
  });
  withWords([{ name: "see off", presets: { example_sentence_1: "We {saw} her {off} at the station." } }], (check) => {
    for (const answer of ["see off", "saw off", "Saw off", "saw  off"]) assert.deepEqual(check(answer), RIGHT, answer);
    for (const answer of ["saw", "off", "saw her off"]) assert.deepEqual(check(answer), WRONG, answer);
  });
  withWords([{ name: "pull off", presets: { example_sentence_1: "{Pulled off} it was." } }], (check) => assert.deepEqual(check("pulled off"), RIGHT));
});

test("the word in kana is not counted, neither as it is saved nor as the sentence has it", () => {
  withWords([{ name: "建つ", presets: { kana: "たつ", example_sentence_1: "駅前に新しいビルが{建っ}て、町がにぎやかになった。" } }], (check) => {
    for (const answer of ["たつ", "タツ", "たっ", "たって"]) assert.match(check(answer).notCounted ?? "", /how it is read/, answer);
    assert.match(check("たつ", "meaning").notCounted ?? "", /how it is read/);
    for (const answer of ["た", "たった", "たてる"]) assert.deepEqual(check(answer), WRONG, answer);
    assert.deepEqual(check("たって", "meaning"), WRONG);
  });
  withWords([{ name: "コーラ", presets: { kana: "コーラ", common_collocations: "コーラを飲む(to drink cola)" } }], (check) => assert.match(check("こーら").notCounted ?? "", /how it is read/));
});

test("another word is not counted when it sounds the same, is listed as similar, or shares a meaning", () => {
  withWords([
    { name: "選ぶ", meaning: "to choose; to select (from several)", presets: { kana: "えらぶ", example_sentence_1: "好きな色を{選ん}でください。", similar_words: "{決める}(きめる, to decide)" } },
    { name: "択ぶ", meaning: "to pick out", presets: { kana: "えらぶ" } }, { name: "セレクトする", meaning: "to select", presets: { kana: "セレクトする" } },
    { name: "押す", meaning: "to push", presets: { kana: "おす" } },
  ], (check) => {
    for (const by of [undefined, "meaning"] as const) {
      assert.match(check("択ぶ", by).notCounted ?? "", /^択ぶ sounds the same/);
      assert.match(check("決める", by).notCounted ?? "", /^決める is close/); // Listed, but not saved.
      assert.match(check("セレクトする", by).notCounted ?? "", /^セレクトする is close/);
      for (const answer of ["押す", "知らない"]) assert.deepEqual(check(answer, by), WRONG, answer);
    }
  });
});

test("explanations in the word's own language are not compared, because two of them can share a part by chance", () => {
  const words: Word[] = [
    { name: "選ぶ", meaning: "いくつかの中から、いいものを決める", presets: { kana: "えらぶ", example_sentence_1: "好きな色を{選ん}でください。" } },
    { name: "探す", meaning: "いくつかの中から、見つけようとする", presets: { kana: "さがす" } },
  ];
  withWords(words, (check) => assert.deepEqual(check("探す"), WRONG), "JP");
  withWords(words, (check) => assert.match(check("探す").notCounted ?? "", /^探す is close/));
});
