import assert from "node:assert/strict";
import test from "node:test";
import { addCalendarDays, localCalendarDay } from "../../src/domain/calendar.js";
import { DOWN, ENTER, ESC, leaveTest, LEFT, RIGHT, withTui } from "../support/tui.js";

const CTRL_R = "\x12";
const CTRL_T = "\x14";

test("Ctrl+R marks a tested word in entry details and removes the mark", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Marks");
    const tested = repository.addEntry(workbook.id, "tested-word", "meaning");
    repository.addEntry(workbook.id, "gray-word", "meaning");
    repository.completePracticeSession(workbook.id, [{ entryId: tested.id, answers: [true] }], "2026-10-01");
  }, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    assert.match(await key(ENTER, /Review +Green · /), /Ctrl\+T star · Ctrl\+R review soon · Ctrl\+E edit · Esc back/);
    const before = localCalendarDay();
    const marked = await key(CTRL_R, /Review +Green △ · /);
    const nextTest = /Marked to review soon\. Next test: (\S+), before other reviews\./.exec(marked)?.[1];
    assert.ok([before, localCalendarDay()].some((day) => addCalendarDays(day, 2) === nextTest));
    assert.match(marked, /Ctrl\+R unmark/);
    assert.match(await key(RIGHT, /Review +New · not tested yet/), /Ctrl\+R learn first · Ctrl\+E edit/);
    assert.match(await key(CTRL_R, /Marked to learn first, before other new words\./), /Review +New △ · not tested yet[\s\S]*Ctrl\+R unmark/);
    assert.match(await key(CTRL_R, /Mark removed\. New words come in the order you added them\./), /Review +New · not tested yet/);
    assert.match(await key(ESC, /Page 1\/1/), /#1 +│ tested-word △/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Review +Green △ · /);
    assert.match(await key(CTRL_R, /Mark removed\./), /Green · (?:next test|due since) Oct 16/);
    assert.doesNotMatch(await key(CTRL_T, /Review +Green ★ · /), /Ctrl\+R/);
    await key(CTRL_R, /Remove the star before marking/);
  });
});

test("Ctrl+R marks a word during practice, and only a finished session saves it", { timeout: 30_000 }, async () => {
  await withTui(14, (repository) => {
    repository.addEntry(repository.createWorkbook("Marks").id, "word", "meaning");
  }, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    const answerAndMark = async () => {
      await key("/test 1", /\/test 1/);
      await key(ENTER, /Question 1 of 1/);
      await key("word", /> word/);
      await key(ENTER, /Correct![\s\S]*Ctrl\+R soon/);
      await key(CTRL_R, /△ Marked\. Next test in 2 days, before other reviews\.[\s\S]*Ctrl\+R unmark/);
    };
    await answerAndMark();
    assert.doesNotMatch(await leaveTest(key), /△/);
    await answerAndMark();
    assert.match(await key("\t", /Enter continue · Esc back/), /△ Marked\./);
    assert.doesNotMatch(await key(CTRL_R, /Ctrl\+R review soon/), /△/);
    await key(CTRL_R, /△ Marked\./);
    await key(ENTER, /1 of 1 right the first time/);
    assert.match(await key(ESC, /Page 1\/1/), /#1 +│ word △/);
  });
});

test("the Appearance setting hides review marks in the list but not stars or entry details", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Marks");
    const marked = repository.addEntry(workbook.id, "marked", "meaning");
    const starred = repository.addEntry(workbook.id, "starred", "meaning");
    repository.completePracticeSession(workbook.id, [
      { entryId: marked.id, answers: [true], reviewSoon: true }, { entryId: starred.id, answers: [true], starred: true },
    ], "2026-10-01");
  }, async ({ key }) => {
    assert.match(await key(ENTER, /Page 1\/1/), /#1 +│ marked △/);
    await key("/setting", /\/setting/);
    await key(ENTER, /Daily goal/);
    await key(LEFT, /Text-to-speech/);
    await key(LEFT, /Tier colors/);
    await key(DOWN, /> Tier colors/);
    await key(DOWN, /> Tier-colored selection/);
    await key(DOWN, /> Stars in the list/);
    await key(DOWN, /> Review marks in the list +‹ On ›/);
    await key(" ", /> Review marks in the list \* +‹ Off ›/);
    await key("\x13", /Saved\./);
    await key(ESC, /←→ tabs/);
    const list = await key(ESC, /Page 1\/1/);
    assert.doesNotMatch(list, /△/);
    assert.match(list, /#2 +│ starred ★/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Review +Green △ · /);
  });
});
