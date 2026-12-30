import assert from "node:assert/strict";
import test from "node:test";
import { centerLine, displayWidth, padLine, rightLine, sliceToWidth, truncate, wrapSpans, wrapText } from "../../src/ui/text-layout.js";

const COMBINED_GA = "\u304b\u3099"; // か and a separate voicing mark, as macOS file names have it.
const FAMILY = "👨‍👩‍👧";

test("width counts terminal cells, not code points", () => {
  for (const [text, width] of [["", 0], ["word", 4], ["日本", 4], ["ｱ", 1], ["ｶﾞ", 2], ["e\u0301", 1], [COMBINED_GA, 2], [FAMILY, 2], ["☕", 2], ["★△…·", 4]] as const) {
    assert.equal(displayWidth(text), width, text);
  }
});

test("a cut always shows an ellipsis and never splits a character", () => {
  assert.equal(truncate("vocabulary", 10), "vocabulary");
  assert.equal(truncate("vocabulary", 6), "vocab…");
  assert.equal(truncate("日本語", 5), "日本…");
  assert.equal(truncate("日本語", 4), "日…"); // Half of 本 would not fit.
  assert.equal(truncate(`${COMBINED_GA}${COMBINED_GA}`, 3), `${COMBINED_GA}…`);
  assert.equal(truncate(`${FAMILY}ab`, 3), `${FAMILY}…`);
  assert.equal(truncate("word", 1), "…");
  assert.equal(truncate("word", 0), "");
  assert.equal(sliceToWidth("日本語", 5), "日本");
});

test("a cut in the middle keeps both ends", () => {
  assert.equal(truncate("/home/words/n4.txt", 11, "middle"), "/home…4.txt");
  assert.equal(truncate("日本語の単語", 7, "middle"), "日…語");
  assert.equal(truncate("word", 1, "middle"), "…");
});

test("padded, centered, and right-aligned lines fill the exact width", () => {
  for (const text of ["", "word", "日本語の単語", COMBINED_GA, "a long line of text"]) {
    for (const width of [0, 1, 2, 7, 12]) {
      for (const line of [padLine(text, width), padLine(text, width, "middle"), centerLine(text, width)]) assert.equal(displayWidth(line), width);
      assert.equal(displayWidth(rightLine(text, width)), width);
    }
  }
  assert.equal(centerLine("ab", 5), " ab  ");
});

test("wrapping keeps characters whole and every line within the width", () => {
  assert.deepEqual(wrapText("日本語", 5), ["日本", "語"]);
  assert.deepEqual(wrapText(`か${COMBINED_GA}`, 2), ["か", COMBINED_GA]);
  assert.deepEqual(wrapText("", 5), [""]);
  assert.deepEqual(wrapText("日", 1), ["日"]);
});

test("styled text breaks between words, and Japanese anywhere except before closing punctuation", () => {
  const lines = (width: number, ...texts: string[]) => wrapSpans(texts.map((text) => ({ text })), width).map((line) => line.map(({ text }) => text).join("|"));
  assert.deepEqual(lines(9, "one two three"), ["one two ", "three"]);
  assert.deepEqual(lines(8, "She is ", "near", "ly", "."), ["She is ", "near|ly|."]); // A word in two styles stays whole.
  assert.deepEqual(lines(6, "日本語です。"), ["日本語", "です。"]);
  assert.deepEqual(lines(4, "日本。"), ["日", "本。"]);
  assert.deepEqual(lines(4, "abcdefghij"), ["abcd", "efgh", "ij"]);
  assert.deepEqual(lines(1, "日"), ["日"]);
  assert.deepEqual(lines(5, ""), [""]);
  const span = { text: "ab cd", color: "red" };
  assert.deepEqual(wrapSpans([span], 3), [[{ text: "ab ", color: "red" }], [{ text: "cd", color: "red" }]]);
});
