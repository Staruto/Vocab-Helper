import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { checkAnswer, type AnswerCheck } from "../../src/domain/answer-check.js";
import { questionSentences } from "../../src/domain/questions.js";
import { presetAttributes } from "../support/questions.js";

/** Checks answers for a word, with its first sentence or with its meaning. */
function withWord(name: string, presets: Record<string, string>, run: (check: (answer: string, by?: "meaning") => AnswerCheck) => void): void {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createWorkbook("N4", "日本語", "JP");
    const entry = repository.addEntry(workbook.id, name, "", undefined, presetAttributes(workbook, presets));
    const { sentence } = questionSentences(workbook.metadataAttributes, entry)[0];
    run((answer, by) => checkAnswer(answer, { entry, workbook, sentence: by === "meaning" ? null : sentence }));
  } finally { repository.close(); }
}

const RIGHT = { right: true };
const WRONG = { right: false };

test("a blank takes the word itself, its form in the sentence, and a longer piece of the sentence", () => {
  withWord("建つ", { kana: "たつ", example_sentence_1: "駅前に新しいビルが{建っ}て、町がにぎやかになった。" }, (check) => {
    for (const answer of ["建つ", " 建つ ", "建っ", "建って", "建って、町が"]) assert.deepEqual(check(answer), RIGHT, answer);
    for (const answer of ["", "建", "建った", "建てる", "て", "ビルが建って"]) assert.deepEqual(check(answer), WRONG, answer);
    assert.deepEqual(check("建って", "meaning"), WRONG);
  });
  withWord("see off", { example_sentence_1: "We {saw} her {off} at the station." }, (check) => {
    for (const answer of ["see off", "saw off", "Saw off", "saw  off"]) assert.deepEqual(check(answer), RIGHT, answer);
    for (const answer of ["saw", "off", "saw her off"]) assert.deepEqual(check(answer), WRONG, answer);
  });
  withWord("pull off", { example_sentence_1: "{Pulled off} it was." }, (check) => assert.deepEqual(check("pulled off"), RIGHT));
});

test("the word in kana is not counted, neither as it is saved nor as the sentence has it", () => {
  withWord("建つ", { kana: "たつ", example_sentence_1: "駅前に新しいビルが{建っ}て、町がにぎやかになった。" }, (check) => {
    for (const answer of ["たつ", "タツ", "たっ", "たって"]) assert.match(check(answer).notCounted ?? "", /how it is read/, answer);
    assert.match(check("たつ", "meaning").notCounted ?? "", /how it is read/);
    for (const answer of ["た", "たった", "たてる"]) assert.deepEqual(check(answer), WRONG, answer);
    assert.deepEqual(check("たって", "meaning"), WRONG);
  });
  withWord("コーラ", { kana: "コーラ", common_collocations: "コーラを飲む(to drink cola)" }, (check) => assert.match(check("こーら").notCounted ?? "", /how it is read/));
});

test("any other word is a mistake, even one that is read the same or listed as similar", () => {
  withWord("熱い", { kana: "あつい", example_sentence_1: "{熱い}お茶をください。", similar_words: "{暑い}(あつい, hot; for the weather), {温かい}(あたたかい, warm)" }, (check) => {
    for (const by of [undefined, "meaning"] as const) for (const answer of ["暑い", "厚い", "温かい", "知らない"]) assert.deepEqual(check(answer, by), WRONG, answer);
  });
});
