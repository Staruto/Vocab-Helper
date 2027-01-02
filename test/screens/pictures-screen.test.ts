import assert from "node:assert/strict";
import test from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import { ENTER, ESC, withTui } from "../support/tui.js";

const PICTURES_ON = `process.env.VOCAB_HELPER_PICTURES = "on";`;

function seed(repository: VocabularyRepository): void {
  const workbook = repository.createWorkbook("N4", "日本語", "JP", [{ position: 1, label: "English", languageCode: "EN" }]);
  repository.addEntry(workbook.id, "凧", "kite");
}

test("a picture stands in for the meaning until Tab, and stays while typing", { timeout: 30_000 }, () => withTui(50, seed, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test 1", /\/test 1/);
  const question = await key(ENTER, /"1;1;\d+;\d+#0;2;/); // The start of a Sixel image.
  assert.match(question, /Picture · write the word/);
  assert.doesNotMatch(question, /kite/);
  const typed = await key("た", /> た/);
  assert.doesNotMatch(typed, /Question 1|kite/); // Only the line with the answer was written.
  assert.match(await key("\t", /kite/), /Tab hide meaning/);
  await key("\x7f", /> /);
  await key("凧", /> 凧/);
  await key(ENTER, /Correct!/);
  await key(ENTER, /Test finished/);
}, 130, PICTURES_ON));

for (const [name, code] of [
  ["in a terminal without pictures", ""],
  ["without the image library", `${PICTURES_ON} Object.defineProperty(process, "platform", { value: "aix" });`], // It has no part for this system here.
]) test(`${name}, a question shows the meaning`, { timeout: 30_000 }, () => withTui(50, seed, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test 1", /\/test 1/);
  assert.doesNotMatch(await key(ENTER, /kite/), /Picture/);
}, 130, code));
