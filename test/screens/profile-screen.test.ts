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

for (const rows of [24, 14]) {
  test(`the profile shows the score of each type where it fits, at ${rows} rows`, { timeout: 30_000 }, () => withTui(rows, seed, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    await key("/profile", /\/profile/);
    const page = await key(ENTER, /Current streak/);
    assert.match(page, /Current daily goal[^]*Esc back/);
    if (rows < 20) return assert.doesNotMatch(page, /Right the first time/);
    assert.match(page, /Right the first time, last 30 days\n *Meaning +1 of 2 +━{10}─{10} +50%\n *Sentence +1 of 1 +━{20} +100%\n/);
    await key(ESC, /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    assert.match(await key(ENTER, /Test types/), /Review +Green[^]*\n *Test types +Meaning ✗ · Sentence ✓\n/);
  }));
}
