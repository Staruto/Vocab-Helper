import assert from "node:assert/strict";
import test from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import { ENTER, ESC, withTui } from "../support/tui.js";

const PICTURES_ON = `process.env.VOCAB_HELPER_PICTURES = "on";`;

function seed(repository: VocabularyRepository): void {
  const workbook = repository.createWorkbook("N4", "日本語", "JP", [{ position: 1, label: "English", languageCode: "EN" }]);
  repository.addEntry(workbook.id, "凧", "kite");
  repository.addEntry(workbook.id, "机", "desk");
}

test("a picture stands in for the meaning until Tab, stays while typing, and its test is not saved", { timeout: 30_000 }, () => withTui(50, seed, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test pictures", /pictures/);
  const question = await key(ENTER, /"1;1;\d+;\d+#0;2;/); // The start of a Sixel image.
  assert.match(question, /Picture · write the word/);
  assert.doesNotMatch(question, /kite/);
  const typed = await key("た", /> た/);
  assert.doesNotMatch(typed, /Question 1|kite/); // Only the line with the answer was written.
  assert.match(await key("\t", /kite/), /Tab hide meaning/);
  await key("\x7f", /> /);
  await key("凧", /> 凧/);
  await key(ENTER, /Correct!/);
  assert.match(await key(ENTER, /Test finished/), /1 of 1 right the first time[^]*Today +0 words/);
  assert.match(await key(ESC, /Page 1\/1/), /Today 0 words/);
}, 130, PICTURES_ON));

test("without pictures in the terminal, a question shows its meaning and the trial says why it cannot start", { timeout: 30_000 }, () => withTui(50, seed, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test pictures", /pictures/);
  await key(ENTER, /This terminal cannot show pictures/);
}, 130));

test("the app works without the image library, and the trial says how to get it", { timeout: 30_000 }, () => withTui(50, seed, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test pictures", /pictures/);
  await key(ENTER, /run npm install/);
}, 130, `${PICTURES_ON} Object.defineProperty(process, "platform", { value: "aix" });`)); // It has no part for this system here.
