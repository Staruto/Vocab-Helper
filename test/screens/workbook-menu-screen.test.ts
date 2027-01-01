import assert from "node:assert/strict";
import { test } from "node:test";
import { addCalendarDays, localCalendarDay } from "../../src/domain/calendar.js";
import { DOWN, ENTER, ESC, UP, withTui } from "../support/tui.js";

const options = { timeout: 45_000 };

test("the menu shows what to review, and its key hints follow the selection", options, () => withTui(24, (repository) => {
  const japanese = repository.createWorkbook("Japanese");
  const words = ["one", "two", "three"].map((word) => repository.addEntry(japanese.id, word, "meaning"));
  repository.completePracticeSession(japanese.id, [{ entryId: words[0].id, answers: [true] }], "2020-01-01"); // Due long ago.
  repository.completePracticeSession(japanese.id, [{ entryId: words[1].id, answers: [true] }], localCalendarDay());
  repository.updateWorkbookSettingsSections(japanese.id, { dailyGoal: 2 });
  repository.createWorkbook("Empty");
  repository.setCurrentWorkbookId(japanese.id);
}, async ({ key }) => {
  let text = await key(DOWN, /> Empty/);
  assert.match(text, /1 word to review today/);
  assert.match(text, /Japanese +Today 1\/2 ━━━━━─────\n +3 words · 1 to review · 1 new/);
  assert.match(text, /Empty +Today 0 words\s+No words yet/);
  assert.match(text, /↑↓ choose · Enter open · Space preview · Ctrl\+E edit · Del delete · Esc exit/);
  text = await key(DOWN, /> \+ New workbook/);
  assert.match(text, /↑↓ choose · Enter create · Esc exit/);
  assert.doesNotMatch(text, /Del delete/);
  await key(DOWN, /> Japanese/);
  await key(UP, /> \+ New workbook/);
  await key(ENTER, /What is the workbook called/);
  await key(ESC, /> Japanese/);
}));

test("Space previews the selected workbook beside the list, and Esc closes it", options, () => withTui(24, (repository) => {
  const japanese = repository.createWorkbook("Japanese");
  const words = ["one", "two", "three", "four"].map((word) => repository.addEntry(japanese.id, word, "meaning"));
  repository.updateWorkbookSettingsSections(japanese.id, { dailyGoal: 2 });
  const today = localCalendarDay();
  repository.completePracticeSession(japanese.id, [{ entryId: words[0].id, answers: [true] }, { entryId: words[3].id, answers: [true] }], addCalendarDays(today, -1));
  repository.setStarred(words[3].id, true);
  repository.completePracticeSession(japanese.id, [{ entryId: words[1].id, answers: [false, true] }], today);
  repository.createWorkbook("Empty");
  repository.setCurrentWorkbookId(japanese.id);
}, async ({ key, resize }) => {
  let text = await key(" ", /Space close preview/);
  assert.match(text, /> Japanese +Today 1\/2 ━+─+ +│ +Japanese +Vocabulary\n/);
  assert.match(text, /\n +4 words +│/);
  assert.doesNotMatch(text, /1 of 2|4 words ·/); // Neither side repeats the other.
  assert.match(text, /To review +nothing · 1 new/);
  assert.match(text, /Streak +2 days · longest 2/);
  assert.match(text, /■ 1 starred +■ 1 no mistakes +■ 1 1-2 mistakes/);
  assert.match(text, /│ +Sun /);
  text = await key(DOWN, /> Empty/);
  assert.match(text, /│ +Open it and use \/add or \/import/);
  assert.doesNotMatch(text, /To review +\d|How well/);
  text = await key(DOWN, /> \+ New workbook/);
  assert.match(text, /Type a name\. Its fields and tags/);
  await key(DOWN, /> Japanese/);
  text = await resize(14, /How well you know them/); // Too short for the calendar as well.
  assert.doesNotMatch(text, /Mon /);
  assert.doesNotMatch(text, /4 words/); // And for two lines per workbook.
  await key(ENTER, /Esc menu/);
  await key(ESC, /Space close preview/); // Still open after coming back.
  text = await key(ESC, /Space preview/);
  assert.doesNotMatch(text, /Streak/);
}, 120));

test("a narrow preview takes the list's place", options, () => withTui(24, (repository) => {
  repository.createWorkbook("First");
  repository.createWorkbook("Second");
}, async ({ key }) => {
  let text = await key(" ", /Space close preview/);
  assert.match(text, /First +Vocabulary · No words yet\s+Today +0 words/);
  assert.doesNotMatch(text, /Second|│/);
  text = await key(DOWN, /Second +Vocabulary/);
  assert.doesNotMatch(text, /First/);
}));

test("the first start explains workbooks and offers to create one", options, () => withTui(24, () => {}, async ({ key, resize }) => {
  const text = await resize(19, /Enter create/);
  assert.match(text, /A workbook holds the words you want to learn/);
  assert.match(text, /> \+ New workbook\s+Type a name\. Its fields and tags/);
  assert.doesNotMatch(text, /to review|Enter open/);
  await key(ENTER, /What is the workbook called/);
}));

test("a narrow menu keeps names and counts but drops the bar", options, () => withTui(24, (repository) => {
  const workbook = repository.createWorkbook("A very long workbook name that must be clipped");
  repository.updateWorkbookSettingsSections(workbook.id, { dailyGoal: 15 });
  repository.setCurrentWorkbookId(workbook.id);
}, async ({ key }) => {
  await key(DOWN, /> \+ New workbook/);
  const text = await key(UP, /> A very long/);
  assert.match(text, /> A very long workbook\S*.* Today 0\/15/);
  assert.doesNotMatch(text, /─ *\n +No words yet/);
  assert.ok(text.split("\n").every((line) => line.length <= 44), text);
}, 44));

test("an Enter pressed while the app starts opens the workbook that was used last", options, () => withTui(24, (repository) => {
  repository.createWorkbook("First");
  repository.setCurrentWorkbookId(repository.createWorkbook("Last used").id);
}, async ({ key }) => {
  assert.match(await key(UP, /Page 1\/1/), /^ +Last used /);
}, 80, `process.stdin.unshift("\\r");`));
