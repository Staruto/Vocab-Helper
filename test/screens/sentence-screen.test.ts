import assert from "node:assert/strict";
import test from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import { presetAttributes } from "../support/questions.js";
import { ENTER, withTui } from "../support/tui.js";

/** Both words were right in a Meaning test. With only Sentence on, 建つ is asked in a sentence, and 机, which has none, by its meaning. */
function seed(repository: VocabularyRepository): void {
  const workbook = repository.createWorkbook("N4", "日本語", "JP", [{ position: 1, label: "English", languageCode: "EN" }]);
  const { id } = repository.addEntry(workbook.id, "建つ", "to be built", undefined, presetAttributes(workbook, {
    kana: "たつ", example_sentence_1: "駅前にビルが{建っ}た。 (A building went up by the station.)", example_sentence_2: "ここに家が{建ち}ます。 (A house will be built here.)",
  }));
  for (const entryId of [id, repository.addEntry(workbook.id, "机", "desk").id]) repository.completePracticeSession(workbook.id, [{ entryId, answers: [true] }], "2020-01-01");
  repository.updateWorkbookSettingsSections(workbook.id, { test: { mode: "learn", types: ["sentence"], words: 5 } });
}

test("a test mixes meanings and sentences, and scores each type", { timeout: 30_000 }, () => withTui(24, seed, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test", /\/test/);
  assert.match(await key(ENTER, /Enter start/), /Meaning +‹ Off › +1 word [^]*Sentence +‹ On › +1 word /);
  let page = await key(ENTER, /Question 1 of 2/);
  for (const [answered, next] of [[/Correct!/, /Question 2 of 2/], [/Correct!/, /Retry round 1/]] as const) {
    if (!page.includes("______")) {
      assert.match(page, /English\s+desk/);
      await key("机", /> 机/);
      await key(ENTER, answered);
      page = await key(ENTER, next);
      continue;
    }
    assert.match(page, /Sentence · fill the blank\s+駅前にビルが______た。\s+A building went up by the station\./);
    assert.match(await key("\t", /English: to be built/), /Tab hide meaning/);
    assert.match(await key("\t", /Tab show meaning/), /______/);
    await key("たった", /> たった/);
    assert.match(await key(ENTER, /Not counted/), /> +Not counted[^>]*That is how it is read\. Write the word itself\./);
    assert.doesNotMatch(await key("立つ", /> 立つ/), /Not counted|how it is read/);
    await key(ENTER, /Incorrect!/);
    assert.match(await key(ENTER, /駅前にビルが建った。/), /建つ +たつ\s+to be built/);
    page = await key(ENTER, next);
  }
  assert.match(page, /question 1 of 1[^]*ここに家が______ます。/);
  await key("建ち", /> 建ち/);
  await key(ENTER, /Correct!/);
  const results = await key(ENTER, /Test finished/);
  assert.match(results, /1 of 2 right the first time/);
  assert.match(results, /Meaning +1 of 1 +━+\n +Sentence +0 of 1 +─+\n/);
  assert.match(results, /Type +Next test *\n +> 建つ +たつ +to be built +Sentence +in 7 days/);
}));
