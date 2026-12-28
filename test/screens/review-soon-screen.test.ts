import assert from "node:assert/strict";
import test from "node:test";
import { addCalendarDays, localCalendarDay } from "../../src/domain/calendar.js";
import { ENTER, ESC, RIGHT, withTui } from "../support/tui.js";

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
    assert.match(await key(ENTER, /Tier:\s+Green/), /Ctrl\+T star \| Ctrl\+R review soon \| Ctrl\+E edit \| Esc back/);
    const before = localCalendarDay();
    const marked = await key(CTRL_R, /Tier:\s+Green △/);
    const nextTest = /Marked to review soon\. Next test: (\S+), before other words\./.exec(marked)?.[1];
    assert.ok([before, localCalendarDay()].some((day) => addCalendarDays(day, 2) === nextTest));
    assert.match(marked, /Ctrl\+R unmark/);
    assert.doesNotMatch(await key(RIGHT, /Tier:\s+Gray/), /Ctrl\+R/);
    await key(CTRL_R, /Only tested words can be marked/);
    assert.match(await key(ESC, /Page 1\/1/), /#1 tested-word △/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Tier:\s+Green △/);
    assert.match(await key(CTRL_R, /Mark removed\./), /Next deadline:\s+2026-10-16/);
    assert.doesNotMatch(await key(CTRL_T, /Tier:\s+Green ★/), /Ctrl\+R/);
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
      await key(ENTER, /Question 1\/1/);
      await key("word", /Answer:.*word/);
      await key(ENTER, /Correct!.*[\s\S]*Ctrl\+R soon/);
      await key(CTRL_R, /Correct! △ Marked\. Next test in 2 days, before other words\.[\s\S]*Ctrl\+R unmark/);
    };
    await answerAndMark();
    assert.doesNotMatch(await key(ESC, /Page 1\/1/), /△/);
    await answerAndMark();
    assert.match(await key("\t", /Enter \/ Esc back/), /△ Marked\./);
    assert.doesNotMatch(await key(CTRL_R, /Ctrl\+R review soon/), /△/);
    await key(CTRL_R, /△ Marked\./);
    await key(ENTER, /Final initial-round score: 1\/1/);
    assert.match(await key(ENTER, /Page 1\/1/), /#1 word △/);
  });
});
