import assert from "node:assert/strict";
import { join } from "node:path";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { presetAttributes } from "../support/questions.js";
import { DOWN, ENTER, ESC, fakeVoice, RIGHT, UP, withTui } from "../support/tui.js";

const WORDS: Record<string, [kana: string, meaning: string]> = {
  増える: ["ふえる", "to increase"], 消える: ["きえる", "to disappear"], 変える: ["かえる", "to change"], 終える: ["おえる", "to finish"], 数える: ["かぞえる", "to count"],
};

/** Words that were right in a Meaning test long ago. Their next tests are all Listening. */
function seed(repository: VocabularyRepository): void {
  const workbook = repository.createWorkbook("N4", "日本語", "JP", [{ position: 1, label: "English", languageCode: "EN" }]);
  for (const [vocabulary, [kana, meaning]] of Object.entries(WORDS)) {
    const { id } = repository.addEntry(workbook.id, vocabulary, meaning, undefined, presetAttributes(workbook, { kana, example_sentence_1: `これは{${vocabulary}}の例です。 (An example.)` }));
    repository.completePracticeSession(workbook.id, [{ entryId: id, answers: [true] }], "2020-01-01");
  }
  repository.updateWorkbookSettingsSections(workbook.id, { test: { mode: "learn", types: ["listening"], words: 5 } });
}

const scores = (repository: VocabularyRepository) => repository.listTypeScores(1, "2020-01-02", "9999-12-31");

/** The meanings on the page, and the word that was played. */
function question(page: string): { word: string; meanings: string[]; right: number } {
  const word = page.match(/Sound \d+: (\S+)/)?.[1] ?? assert.fail(`Nothing was played:\n${page}`);
  const meanings = [...page.matchAll(/^ +(?:> )?\d {2}(to \w+)/gm)].map(([, meaning]) => meaning);
  return { word, meanings, right: meanings.indexOf(WORDS[word][1]) + 1 };
}

test("a Listening question plays a word, then asks which of four meanings it has", { timeout: 30_000 }, () => withTui(24, seed, async ({ key, directory }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test 3", /\/test 3/);
  let page = await key(ENTER, /listen$/m);
  assert.match(page, /Question 1 of 3\s+Listening · choose the meaning/);
  assert.match(page, /^ +P play again · Tab can't listen · Esc leave$/m);
  assert.deepEqual(question(page).meanings, []);
  page = await key("1", /0-4 or ↑↓ Enter choose · P play again · Tab can't listen · Esc leave/); // Too early to be an answer.
  let { word, meanings, right } = question(page);
  assert.equal(meanings.length, 4);
  assert.ok(right);
  assert.doesNotMatch(page, new RegExp(`listen$|${WORDS[word][0]}|An example`, "m"));

  assert.deepEqual(question(await key("p", /Sound 2/)), { word, meanings, right }); // The meanings stay on the page.
  assert.match(await key(UP, /> 0 /), /^ +4 {2}to \w+\s+> 0 {2}I don't know/m); // One step up from the first meaning, so that no other key is needed.
  assert.match(await key(UP, /> 4 /), new RegExp(`> 4 {2}${meanings[3]}`));
  await key(DOWN, /> 0 /);
  for (let row = 1; row <= right; row++) page = await key(DOWN, new RegExp(`> ${row} {2}${meanings[row - 1]}`)); // Goes around the list.
  page = await key(ENTER, /Correct!/);
  assert.match(page, new RegExp(`^ +${word} {3}${WORDS[word][0]}$`, "m"));
  for (const [index, meaning] of meanings.entries()) {
    const [other, [kana]] = Object.entries(WORDS).find(([, [, text]]) => text === meaning)!;
    assert.match(page, new RegExp(`${index + 1} {2}${meaning} +${other} +${kana}${index + 1 === right ? " +Correct!" : " *"}$`, "m"));
  }
  assert.match(page, new RegExp(`これは${word}の例です。\\s+An example\\.`));
  assert.match(page, /P vocabulary · 1 example · S stop · Ctrl\+T star · Ctrl\+R review soon · Tab view details · Enter continue · Esc leave/);

  await key(ENTER, /Question 2 of 3/);
  ({ word, right } = question(await key("", /0 {2}I don't know/)));
  const wrong = right % 4 + 1;
  page = await key("１２３４"[wrong - 1], /Incorrect!/); // From a Japanese input method.
  assert.match(page, new RegExp(`${wrong} {2}to .+ Incorrect!$`, "m"));
  assert.match(page, new RegExp(`${right} {2}to .+ ${word} .+ Right answer$`, "m"));

  await key(ENTER, /Question 3 of 3/);
  const missed = question(await key("", /0 {2}I don't know/));
  await key(UP, /> 0 {2}I don't know/);
  page = await key(ENTER, /Missed/);
  assert.match(page, new RegExp(`${missed.right} {2}to .+ ${missed.word} .+ Missed$`, "m"));
  assert.doesNotMatch(page, /orrect!|Right answer/);

  for (const expected of [word, missed.word]) {
    await key(ENTER, /Retry round 1 · question \d of 2/);
    const again = question(await key("", /0 {2}I don't know/));
    assert.equal(again.word, expected);
    await key(String(again.right), /Correct!/);
  }
  assert.match(await key(ENTER, /right the first time/), /1 of 3 right the first time/);
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { assert.deepEqual(scores(repository), [{ type: "listening", right: 1, total: 3 }]); } finally { repository.close(); }
}, 120, fakeVoice(400)));

test("without a sound, or when Tab is pressed, a Listening question asks for the word by its meaning", { timeout: 30_000 }, () => withTui(14, seed, async ({ key, directory }) => {
  await key(ENTER, /Page 1\//);
  await key("/test 5", /\/test 5/);
  for (let number = 1; number <= 5; number++) {
    let page = await key(ENTER, /Enter submit|0 {2}I don't know/);
    const isBroken = page.includes("No sound: Connection refused. This word is asked by its meaning instead.");
    if (!isBroken) {
      assert.equal(question(page).meanings.length, 4);
      page = await key("\t", /Enter submit/);
    }
    assert.match(page, new RegExp(`Question ${number} of 5 {3}Meaning`));
    const [word] = Object.entries(WORDS).find(([, [, meaning]]) => page.includes(meaning))!;
    assert.equal(/増える|消える/.test(word), isBroken);
    await key(word, new RegExp(`> ${word}`));
    assert.doesNotMatch(await key(ENTER, /Correct!/), /No sound/);
  }
  await key(ENTER, /5 of 5 right the first time/);
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { assert.deepEqual(scores(repository), [{ type: "meaning", right: 5, total: 5 }]); } finally { repository.close(); }
}, 80, fakeVoice(100, /増える|消える/)));

test("only Japanese workbooks have Listening in Settings, and it is off at first", { timeout: 30_000 }, () => withTui(24, (repository) => {
  repository.createWorkbook("English", "Word", "EN");
  repository.createWorkbook("Japanese", "日本語", "JP");
}, async ({ key, directory }) => {
  const openTestTab = async (name: string): Promise<string> => {
    await key(ENTER, new RegExp(`${name}[\\s\\S]*Page 1\\/1`));
    await key("/setting", /\/setting/);
    await key(ENTER, /General +Attributes/);
    for (const field of [/Fields that every word/, /Organize tags/, /Default import file/]) await key(RIGHT, field);
    return key(RIGHT, /Meaning questions/);
  };
  assert.doesNotMatch(await openTestTab("English"), /Listening/);
  await key(ESC, /Page 1\/1/);
  await key(ESC, /> English/);
  await key(DOWN, /> Japanese/);
  assert.match(await openTestTab("Japanese"), /Sentence questions +‹ On ›\s+Listening questions +‹ Off ›/);
  for (const row of [/> Mode/, /> Meaning questions/, /> Sentence questions/, /> Listening questions/]) await key(DOWN, row);
  assert.match(await key(" ", /> Listening questions \* +‹ On ›/), /Hear the word, choose its meaning out of four\. This needs a voice from\s+Text-to-speech\./);
  for (const row of [/> Sentence questions/, /> Meaning questions/, /> Mode/, /←→ tabs/]) await key(UP, row);
  await key(ESC, /Unsaved settings changes/);
  await key(ENTER, /Page 1\/1/);
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { assert.deepEqual(repository.listWorkbooks().map(({ testSettings }) => testSettings.types), [["meaning", "sentence"], ["meaning", "sentence", "listening"]]); } finally { repository.close(); }
}));
