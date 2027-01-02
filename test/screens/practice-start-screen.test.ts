import assert from "node:assert/strict";
import test from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import type { TestMode, TestType } from "../../src/domain/questions.js";
import { presetAttributes } from "../support/questions.js";
import { DOWN, ENTER, ESC, fakeVoice, leaveTest, LEFT, RIGHT, UP, withTui } from "../support/tui.js";

const TYPES = ["Meaning", "Sentence"];

/** Two new words, and words that were right in a Meaning test long ago. Every second one of these has a sentence. */
function seed(repository: VocabularyRepository, testedWords: number, types: TestType[] = ["meaning", "sentence"], mode: TestMode = "learn"): void {
  const workbook = repository.createWorkbook("N4", "日本語", "JP", [{ position: 1, label: "English", languageCode: "EN" }]);
  for (let index = 0; index < testedWords; index++) {
    const sentence: Record<string, string> = index % 2 ? { example_sentence_1: `これは単語${index}です。` } : {};
    const { id } = repository.addEntry(workbook.id, `単語${index}`, `meaning ${index}`, undefined, presetAttributes(workbook, sentence));
    repository.completePracticeSession(workbook.id, [{ entryId: id, answers: [true] }], "2020-01-01");
  }
  for (const word of ["机", "本"]) repository.addEntry(workbook.id, word, "new word");
  repository.updateWorkbookSettingsSections(workbook.id, { test: { mode, types, words: 5 } });
}

/** What the page says about a type: whether it is on, and how many words of this test get it. */
function typeRows(page: string, types = TYPES): Array<[state: string, words: number]> {
  return types.map((name) => {
    const [, state, words] = page.match(new RegExp(`^ +(?:> )?${name} +‹ (On|Off) › *(?:(\\d+) words?)?`, "m")) ?? assert.fail(`No ${name} row:\n${page}`);
    return [state, Number(words ?? 0)];
  });
}

test("/test shows the choices from Settings, which can be changed for one test", { timeout: 30_000 }, () => withTui(24, (repository) => seed(repository, 4), async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test", /\/test/);
  let page = await key(ENTER, /Enter start/);
  assert.match(page, /Test - N4\s+4 to review · 2 new · today 0\s+Mode +‹ Learn › +2 new +new words first, then reviews\s+Test type +In this test/);
  assert.match(page, /> Start +5 words, 5 questions/);
  assert.match(page, /These come from Settings, Test\. Changes here are for this test only\./);
  assert.equal(typeRows(page).reduce((total, [, words]) => total + words, 0), 5);

  page = await key(UP, /> Words +‹ 5 ›/);
  assert.match(page, /←→ change/);
  const all = typeRows(await key(RIGHT, /‹ 6 ›/)); // There are no more.
  assert.deepEqual(all, [["On", 4], ["On", 2]]); // New words, and those without a sentence, get Meaning.

  page = await key(UP, /> Listening +‹ Off › +needs a voice/);
  assert.match(page, /Listening needs a voice\. Set one up in Settings, Text-to-speech\./);
  page = await key(UP, /> Sentence/);
  assert.match(page, /Each word gets new types first, then missed ones, then its oldest one\./);
  page = await key(LEFT, /Sentence +‹ Off ›/);
  assert.deepEqual(typeRows(page), [["On", 6], ["Off", 0]]);
  await key(UP, /> Meaning/);
  page = await key(" ", /At least one type of question stays on\./);
  assert.deepEqual(typeRows(page), [["On", 6], ["Off", 0]]);
  // Without Meaning, new words still start with it, and it steps in for words without a sentence.
  await key(DOWN, /> Sentence/);
  await key(RIGHT, /Sentence +‹ On ›/);
  await key(UP, /> Meaning/);
  page = await key(RIGHT, /Meaning +‹ Off ›/);
  assert.deepEqual(typeRows(page), [["Off", 4], ["On", 2]]);
  assert.match(page, /new words and ones without a sentence[^]*Words +‹ 6 ›[^]*New words start with Meaning, also when it is off\./);
  assert.deepEqual(typeRows(await key(LEFT, /Meaning +‹ On ›[^]*Words +‹ 6 ›/)), all);

  page = await key(UP, /> Mode +‹ Learn ›/);
  assert.match(page, /New words come first, oldest first\. Words to review fill up the rest\./);
  page = await key(RIGHT, /> Mode +‹ Review › +reviews only, no new words/);
  assert.match(page, /Words +‹ 4 ›[^]*Words that you have tested before\. New words wait for a Learn test\./);
  assert.deepEqual(typeRows(page), [["On", 2], ["On", 2]]);
  await key(DOWN, /> Meaning/);
  assert.match(await key(LEFT, /Meaning +‹ Off ›/), /only for words without a sentence[^]*Each word gets new types first/);

  await key(ENTER, /Question 1 of 4/); // Enter starts from every row.
  await leaveTest(key);
  await key("/test", /\/test/);
  page = await key(ENTER, /> Start +5 words, 5 questions/);
  assert.deepEqual(typeRows(page).map(([state]) => state), ["On", "On"]);
  assert.match(page, /Mode +‹ Learn › +2 new/);
  await key(DOWN, /> Mode/); // The rows go around.
  await key(ESC, /Page 1\/1/);
  await key("/test 2", /\/test 2/);
  await key(ENTER, /Question 1 of 2/); // A number starts at once.
}));

test("the test asks as many words of each type as the start page showed", { timeout: 30_000 }, () => withTui(24, (repository) => seed(repository, 20), async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/test", /\/test/);
  const shown = typeRows(await key(ENTER, /Enter start/)).map(([, words]) => words);
  const asked = [0, 0];
  let page = await key(ENTER, /Question 1 of 5/);
  for (let question = 1; question <= 5; question++) {
    asked[/Sentence · fill the blank/.test(page) ? 1 : 0]++;
    await key("x", /> x/);
    await key(ENTER, /Incorrect!/);
    await key(ENTER, /Enter continue/);
    page = await key(ENTER, question < 5 ? new RegExp(`Question ${question + 1} of 5`) : /Retry round 1/);
  }
  assert.deepEqual(asked, shown);
}));

test("with a voice, Listening takes its share of the words", { timeout: 30_000 }, () => withTui(24, (repository) => seed(repository, 4, ["sentence", "listening"], "review"), async ({ key }) => {
  const types = [...TYPES, "Listening"];
  await key(ENTER, /Page 1\//);
  await key("/test", /\/test/);
  await key(ENTER, /Enter start/);
  let page = await key(UP, /> Words +‹ 4 ›/); // The new words are left out.
  const shown = typeRows(page, types), [meaning, [, sentences], [, sounds]] = shown;
  assert.deepEqual([meaning, sentences + sounds], [["Off", 0], 4]);
  assert.ok(sounds >= 2); // Every word can be heard, and two of them have no sentence.
  assert.match(page, /hear the word, choose its meaning/);
  await key(UP, /> Listening/);
  page = await key(LEFT, /Listening +‹ Off ›/);
  assert.deepEqual(typeRows(page, types), [["Off", 2], ["On", 2], ["Off", 0]]);
  assert.deepEqual(typeRows(await key(RIGHT, /Listening +‹ On ›/), types), shown); // Each word keeps its type.
  await key(ENTER, /Question 1 of 4/);
}, 100, fakeVoice(50)));

test("without a voice, a test that only listens asks for the words by their meanings", { timeout: 30_000 }, () => withTui(24, (repository) => seed(repository, 4, ["listening"]), async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/test", /\/test/);
  assert.deepEqual(typeRows(await key(ENTER, /Enter start/), [...TYPES, "Listening"]), [["On", 5], ["Off", 0], ["Off", 0]]);
  await key(ESC, /Page 1\//);
  await key("/test 3", /\/test 3/);
  assert.doesNotMatch(await key(ENTER, /Enter submit/), /No sound/);
}));

test("without new words, every mode asks the same", { timeout: 30_000 }, () => withTui(24, (repository) => {
  seed(repository, 3);
  for (const { id, lastTested } of repository.listEntries(repository.listWorkbooks()[0].id)) if (lastTested === null) repository.deleteEntry(id);
}, async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/test", /\/test/);
  await key(ENTER, /Mode +‹ Learn › +0 new[^]*Words +‹ 3 ›/);
  assert.match(await key(DOWN, /> Mode/), /No new words are left, so every mode asks the same words\./);
  await key(LEFT, /> Mode +‹ Auto ›[^]*Words +‹ 3 ›/);
}));

test("Auto shows how many of today's new words are left", { timeout: 30_000 }, () => withTui(24, (repository) => {
  seed(repository, 4, ["meaning"], "auto");
  const { id } = repository.listWorkbooks()[0];
  for (const word of ["山", "川"]) repository.addEntry(id, word, "new word");
  repository.setWorkbookDailyGoal(id, 3);
}, async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/test", /\/test/);
  await key(ENTER, /Mode +‹ Auto › +3 new +3 new words a day, then reviews[^]*Words +‹ 5 ›/);
  await key(DOWN, /> Mode[^]*Up to 3 new words a day, 0 so far today\. Reviews fill up the rest\./);
  await key(RIGHT, /> Mode +‹ Learn › +4 new/);
  await key(LEFT, /> Mode +‹ Auto › +3 new/);
  await key(ENTER, /Question 1 of 5/);
}));

test("a Review test of new words has nothing to ask", { timeout: 30_000 }, () => withTui(24, (repository) => seed(repository, 0, ["sentence"], "review"), async ({ key, pieces }) => {
  await key(ENTER, /Page 1\//);
  await key("/test 2", /\/test 2/);
  await key(ENTER, /All words here are new\. A Learn test asks them\./);
  await key(ESC, /Page 1\//);
  await key("/test", /\/test/);
  const page = await key(ENTER, /> Start +0 words, 0 questions/);
  assert.match(page, /Words +‹ 0 ›[^]*All words here are new\. A Learn test asks them\./);
  assert.doesNotMatch(page, /Enter start/);
  await pieces([ENTER, UP], /> Words +‹ 0 ›/); // Enter and the arrows change nothing here.
  await pieces([RIGHT, DOWN], /> Start/);
  await key(DOWN, /> Mode +‹ Review ›/);
  const learn = await key(LEFT, /Words +‹ 2 ›[^]*Enter start/);
  assert.deepEqual(typeRows(learn), [["Off", 2], ["On", 0]]);
  assert.match(learn, /Mode +‹ Learn › +2 new[^]*only for new words/);
  await key(ENTER, /Question 1 of 2/);
}));

test("a workbook without words has nothing to choose", { timeout: 30_000 }, () => withTui(24, (repository) => { repository.createWorkbook("Empty"); }, async ({ key }) => {
  await key(ENTER, /Empty/);
  await key("/test", /\/test/);
  await key(ENTER, /No entries available in Empty\./);
}));
