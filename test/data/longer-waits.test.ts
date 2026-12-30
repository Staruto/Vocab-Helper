import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { addCalendarDays } from "../../src/domain/calendar.js";

const LAST_DAY = "2026-10-20";

function withRepository(run: (repository: VocabularyRepository, workbookId: number) => void): void {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-longer-waits-"));
  const repository = new VocabularyRepository(join(directory, "test.db"));
  try { run(repository, repository.createWorkbook("Waits").id); }
  finally { repository.close(); rmSync(directory, { recursive: true, force: true }); }
}

/** Adds a word answered correctly in this many sessions in a row, the last one on LAST_DAY. */
function addWord(repository: VocabularyRepository, workbookId: number, name: string, streak: number): number {
  const { id } = repository.addEntry(workbookId, name, "meaning");
  for (let session = 1; session <= streak; session++) {
    repository.completePracticeSession(workbookId, [{ entryId: id, answers: [true] }], addCalendarDays(LAST_DAY, session - streak));
  }
  return id;
}

test("words right 3 and 5 times in a row wait 30 and 60 days, until a mistake", () => {
  withRepository((repository, workbookId) => {
    assert.equal(repository.getWorkbook(workbookId)!.longerWaits, true);
    const deadline = (id: number) => repository.getEntry(id)!.nextTestDeadline;
    const words = [1, 2, 3, 4, 5, 6].map((streak) => addWord(repository, workbookId, `word-${streak}`, streak));
    assert.deepEqual(words.map(deadline), [15, 15, 30, 30, 60, 60].map((days) => addCalendarDays(LAST_DAY, days)));
    repository.completePracticeSession(workbookId, [{ entryId: words[5], answers: [false, true] }], LAST_DAY);
    assert.equal(deadline(words[5]), addCalendarDays(LAST_DAY, 7));
    repository.completePracticeSession(workbookId, [{ entryId: words[5], answers: [true] }], LAST_DAY);
    assert.equal(deadline(words[5]), addCalendarDays(LAST_DAY, 15));
  });
});

test("a word marked to review soon starts its count again at the next session", () => {
  withRepository((repository, workbookId) => {
    const id = addWord(repository, workbookId, "word", 4);
    const practice = (reviewSoon = false) => repository.completePracticeSession(workbookId, [{ entryId: id, answers: [true], reviewSoon }], LAST_DAY)[0];
    repository.setReviewSoon(id, true);
    assert.equal(repository.setReviewSoon(id, false).correctStreak, 4);
    repository.setReviewSoon(id, true);
    const checked = practice();
    assert.deepEqual([checked.correctStreak, checked.nextTestDeadline], [1, addCalendarDays(LAST_DAY, 15)]);
    assert.deepEqual([practice(), practice(true), practice(), practice()].map((entry) => entry.correctStreak), [2, 1, 1, 2]);
  });
});

test("switching longer waits reschedules only the words it applies to, in that workbook", () => {
  withRepository((repository, workbookId) => {
    const otherWorkbook = repository.createWorkbook("Other").id;
    const deadline = (id: number) => repository.getEntry(id)!.nextTestDeadline;
    const waits = (days: number) => addCalendarDays(LAST_DAY, days);
    const [short, medium, long, starred, marked] = [2, 3, 5, 5, 5].map((streak, index) => addWord(repository, workbookId, `word-${index}`, streak));
    const other = addWord(repository, otherWorkbook, "other", 5);
    repository.setStarred(starred, true);
    const markedDeadline = repository.setReviewSoon(marked, true).nextTestDeadline;

    assert.equal(repository.updateWorkbookSettingsSections(workbookId, { longerWaits: false }).longerWaits, false);
    assert.deepEqual([short, medium, long, starred, other].map(deadline), [15, 15, 15, 60, 60].map(waits));
    assert.equal(deadline(marked), markedDeadline);
    assert.equal(repository.setReviewSoon(marked, false).nextTestDeadline, waits(15));
    assert.equal(repository.setStarred(starred, false).nextTestDeadline, waits(15));
    repository.completePracticeSession(workbookId, [{ entryId: medium, answers: [true] }], LAST_DAY);
    assert.equal(deadline(medium), waits(15));

    repository.updateWorkbookSettingsSections(workbookId, { longerWaits: true });
    assert.deepEqual([short, medium, long, starred, marked, other].map(deadline), [15, 30, 60, 60, 60, 60].map(waits));
    repository.updateWorkbookSettingsSections(workbookId, { dailyGoal: 5 });
    assert.equal(repository.getWorkbook(workbookId)!.longerWaits, true);
  });
});
