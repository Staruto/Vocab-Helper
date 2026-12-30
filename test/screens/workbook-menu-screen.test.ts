import assert from "node:assert/strict";
import { test } from "node:test";
import { localCalendarDay } from "../../src/domain/calendar.js";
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
  assert.match(text, /↑↓ choose · Enter open · Ctrl\+E edit · Del delete · Esc exit/);
  text = await key(DOWN, /> \+ New workbook/);
  assert.match(text, /↑↓ choose · Enter create · Esc exit/);
  assert.doesNotMatch(text, /Del delete/);
  await key(DOWN, /> Japanese/);
  await key(UP, /> \+ New workbook/);
  await key(ENTER, /Workbook name:/);
  await key(ESC, /> Japanese/);
}));

test("the first start explains workbooks and offers to create one", options, () => withTui(24, () => {}, async ({ key, resize }) => {
  const text = await resize(19, /Enter create/);
  assert.match(text, /A workbook holds the words you want to learn/);
  assert.match(text, /> \+ New workbook\s+Four short questions/);
  assert.doesNotMatch(text, /to review|Enter open/);
  await key(ENTER, /Workbook name:/);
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
