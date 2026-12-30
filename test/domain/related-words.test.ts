import assert from "node:assert/strict";
import test from "node:test";
import { oppositeDirection, parseRelatedWord, shownReading, splitPhrases } from "../../src/domain/related-words.js";

test("an explanation is taken apart into reading, direction, meaning, and usage", () => {
  assert.deepEqual(parseRelatedWord({ word: "閉まる", explanation: "しまる, 自動詞, to close by itself: ドアが閉まる" }),
    { word: "閉まる", reading: "しまる", direction: "自", note: "to close by itself", usage: "ドアが閉まる" });
  assert.deepEqual(parseRelatedWord({ word: "無くす", explanation: "他動詞、to lose something：鍵を無くす" }),
    { word: "無くす", reading: "", direction: "他", note: "to lose something", usage: "鍵を無くす" });
  assert.deepEqual(parseRelatedWord({ word: "反復する", explanation: "はんぷくする; formal: for study" }),
    { word: "反復する", reading: "はんぷくする", direction: "", note: "formal: for study", usage: "" });
  assert.deepEqual(parseRelatedWord({ word: "開ける", explanation: "あける" }), { word: "開ける", reading: "あける", direction: "", note: "", usage: "" });
  assert.deepEqual(parseRelatedWord({ word: "defer" }), { word: "defer", reading: "", direction: "", note: "", usage: "" });
});

test("only kana that fit the word count as its reading", () => {
  for (const explanation of ["ていねい, polite", "のむ, polite", "polite, のみます"]) {
    assert.deepEqual(parseRelatedWord({ word: "飲みます", explanation }), { word: "飲みます", reading: "", direction: "", note: explanation, usage: "" });
  }
  assert.equal(parseRelatedWord({ word: "消しゴム", explanation: "けしごむ, eraser" }).reading, "けしごむ");
});

test("a reading that repeats a word written in kana is not shown", () => {
  assert.equal(shownReading("コーヒー", "こーひー"), "");
  assert.equal(shownReading("なくなる", "なくなる"), "");
  assert.equal(shownReading("閉める", " しめる "), "しめる");
  assert.equal(shownReading("word", ""), "");
});

test("the partner of an intransitive verb is transitive, and the other way around", () => {
  assert.deepEqual((["自", "他", ""] as const).map(oppositeDirection), ["他", "自", ""]);
});

test("collocations split at any usual separator outside parentheses", () => {
  const phrases = ["窓を閉める", "店を閉める", "鍵"];
  for (const separator of ["、", ", ", "; ", "；", "，", " / ", "／"]) assert.deepEqual(splitPhrases(phrases.join(separator)), phrases, separator);
  assert.deepEqual(splitPhrases("一週間(七日間、毎日)、postpone until/till"), ["一週間(七日間、毎日)", "postpone until/till"]);
  assert.deepEqual(splitPhrases(" 、猫、 "), ["猫"]);
  assert.deepEqual(splitPhrases(""), []);
});
