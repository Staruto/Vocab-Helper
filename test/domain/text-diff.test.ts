import assert from "node:assert/strict";
import test from "node:test";
import { diffWords, type DiffSpan } from "../../src/domain/text-diff.js";

/** Shows changed parts in brackets. */
const show = (spans: DiffSpan[]) => spans.map((span) => span.changed ? `[${span.text}]` : span.text).join("");
const diff = (before: string, after: string) => { const spans = diffWords(before, after); return [show(spans.before), show(spans.after)]; };

test("marks only the words that differ, also without spaces between them", () => {
  assert.deepEqual(diff("rule; regulation", "rule; regulation; order"), ["rule; regulation", "rule; regulation[; order]"]);
  assert.deepEqual(diff("夜10時までに帰る", "夜11時までに帰る"), ["夜[10]時までに帰る", "夜[11]時までに帰る"]);
  assert.deepEqual(diff("holidays", "consecutive holidays; long weekend"), ["holidays", "[consecutive ]holidays[; long weekend]"]);
});

test("leaves rewritten, one-sided, and very long values unmarked", () => {
  assert.deepEqual(diff("rule; regulation", "to become able to, to come to"), ["rule; regulation", "to become able to, to come to"]);
  assert.deepEqual(diff("", "new"), ["", "new"]);
  assert.deepEqual(diff("名詞", "連語"), ["名詞", "連語"]);
  const long = "word ".repeat(600);
  assert.deepEqual(diff(long, `${long}more`), [long, `${long}more`]);
});

test("keeps the whole text of both versions", () => {
  const before = "寮の{規則}で、夜10時までに帰らないといけないんです。 (I have to be back by 10 p.m.)";
  const after = "寮の{規則}で、毎晩11時までに帰らないといけない。 (I must be back by 11 p.m.)";
  const spans = diffWords(before, after);
  assert.equal(spans.before.map((span) => span.text).join(""), before);
  assert.equal(spans.after.map((span) => span.text).join(""), after);
  assert.ok(spans.after.some((span) => span.changed));
});
