import assert from "node:assert/strict";
import test from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import { addCalendarDays, localCalendarDay } from "../../src/domain/calendar.js";
import { presetAttributes } from "../support/questions.js";
import { ENTER, ESC, withTui } from "../support/tui.js";

/** Three tests in the last 30 days, and one the day before. */
function seed(repository: VocabularyRepository): void {
  const workbook = repository.createWorkbook("N4", "日本語", "JP");
  const { id } = repository.addEntry(workbook.id, "机", "desk", undefined, presetAttributes(workbook, { example_sentence_1: "これは机です。" }));
  const save = (daysAgo: number, type: "meaning" | "sentence", ...answers: boolean[]) => repository.completePracticeSession(workbook.id, [{ entryId: id, type, answers }], addCalendarDays(localCalendarDay(), -daysAgo));
  save(30, "meaning", true);
  save(29, "meaning", true);
  save(1, "meaning", false, true);
  save(0, "sentence", true);
}

/** A second workbook, without practice. */
function seedTwo(repository: VocabularyRepository): void {
  seed(repository);
  repository.setCurrentWorkbookId(repository.listWorkbooks()[0].id);
  repository.addEntry(repository.createWorkbook("N5", "日本語", "JP").id, "犬", "dog");
}

for (const [rows, columns] of [[24, 120], [24, 80], [14, 80]]) {
  test(`the profile shows the workbook's progress at ${columns}x${rows}`, { timeout: 30_000 }, () => withTui(rows, seed, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    await key("/profile", /\/profile/);
    const page = await key(ENTER, /days? in a row/);
    assert.match(page, /Profile - N4 *\n *1 word · today 1\n/);
    assert.match(page, /■ 1 no mistakes/);
    assert.match(page, /Nothing waiting · no more in the next 14 days/);
    assert.match(page, /2 days in a row · your longest so far/);
    assert.match(page, /Right the first time, last 30 days *\n.*Meaning +1 of 2 +━+─+ +50%\n.*Sentence +1 of 1 +━+ +100%\n/);
    assert.equal(/Sun( [·■ ])+/.test(page), rows === 24);
    assert.match(page, /\n *Esc back$/); // There is no other workbook to go to.
    await key(ESC, /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    assert.match(await key(ENTER, /Test types/), /Review +Green[^]*\n *Test types +Meaning ✗ · Sentence ✓\n/);
  }, columns));
}

test("Tab shows the next workbook's profile, and Esc goes back to the open one", { timeout: 30_000 }, () => withTui(24, seedTwo, async ({ key }) => {
  await key(ENTER, /机/);
  await key("/profile", /\/profile/);
  assert.match(await key(ENTER, /Profile - N4/), /Tab next workbook · Esc back/);
  assert.match(await key("\t", /Profile - N5/), /■ 1 not tested yet[^]*No tests in that time[^]*No practice yet/);
  await key("\t", /Profile - N4/);
  await key("\x1b[Z", /Profile - N5/); // Shift+Tab
  assert.match(await key(ESC, /Page 1\/1/), /机/);
}));
