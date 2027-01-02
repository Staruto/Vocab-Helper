import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { runSchemaMigrations, SCHEMA_MIGRATIONS } from "../../src/data/schema.js";

function withRepository(run: (repository: VocabularyRepository, workbookId: number) => void): void {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-review-soon-"));
  const repository = new VocabularyRepository(join(directory, "test.db"));
  try { run(repository, repository.createWorkbook("Marks").id); }
  finally { repository.close(); rmSync(directory, { recursive: true, force: true }); }
}

const setToday = (t: TestContext, day: number) => t.mock.timers.setTime(new Date(2026, 9, day, 12).getTime());

test("marking a tested word schedules it 2 days later, and unmarking restores the normal deadline", (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 5, 12) });
  withRepository((repository, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = (answers: boolean[], day: string) => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers }], day)[0];
    practice([false, true], "2026-10-01");
    const marked = repository.setReviewSoon(entry.id, true);
    assert.deepEqual([marked.tier, marked.reviewSoon, marked.nextTestDeadline], ["yellow", true, "2026-10-07"]);
    setToday(t, 6);
    assert.deepEqual(repository.setReviewSoon(entry.id, true), marked);
    const unmarked = repository.setReviewSoon(entry.id, false);
    assert.deepEqual([unmarked.reviewSoon, unmarked.nextTestDeadline], [false, "2026-10-08"]);
  });
});

test("a session clears the mark after either answer, or sets it again", () => {
  withRepository((repository, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = (answers: boolean[], day: string, reviewSoon?: boolean) => {
      const saved = repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers, reviewSoon }], day)[0];
      return [saved.errorCount, saved.reviewSoon, saved.nextTestDeadline];
    };
    assert.deepEqual(practice([true], "2026-10-01", true), [0, true, "2026-10-03"]);
    assert.deepEqual(practice([true], "2026-10-03", true), [0, true, "2026-10-05"]);
    assert.deepEqual(practice([true], "2026-10-05"), [0, false, "2026-10-20"]);
    repository.setReviewSoon(entry.id, true);
    assert.deepEqual(practice([false, true], "2026-10-07"), [1, false, "2026-10-14"]);
  });
});

test("a word is never both starred and marked", () => {
  withRepository((repository, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers: [true], reviewSoon: true }], "2026-10-01");
    const starred = repository.setStarred(entry.id, true);
    assert.deepEqual([starred.starred, starred.reviewSoon, starred.nextTestDeadline], [true, false, "2026-11-30"]);
    assert.throws(() => repository.setReviewSoon(entry.id, true), /Remove the star/);
  });
});

test("edits keep or reset the mark with the test data", () => {
  withRepository((repository, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers: [true], reviewSoon: true }], "2026-10-01");
    assert.equal(repository.updateEntry(entry.id, "word", "edited", undefined, {}, [], { preserveTestData: true }).reviewSoon, true);
    assert.equal(repository.updateEntry(entry.id, "word", "reset").reviewSoon, false);
  });
});

test("marked words wait behind everything else, then come first with the oldest mark leading", (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 20, 12) });
  withRepository((repository, workbookId) => {
    const add = (name: string, day?: string, answers = [true], starred = false) => {
      const entry = repository.addEntry(workbookId, name, "meaning");
      if (day) repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers, starred }], day);
      return entry.id;
    };
    const newer = add("marked-newer", "2026-08-01", [false, false, false, true]);
    const older = add("marked-older", "2026-08-01");
    add("new");
    add("due-errors", "2026-08-01", [false, false, true]);
    add("due-green", "2026-08-01");
    add("future", "2026-10-19");
    add("future-star", "2026-10-19", [true], true);
    const names = () => repository.listPracticeOrder(workbookId).map(({ id }) => repository.getEntry(id)!.vocabulary);
    const others = ["due-errors", "due-green", "future", "future-star"];
    repository.setReviewSoon(older, true);
    setToday(t, 21);
    repository.setReviewSoon(newer, true);
    assert.deepEqual(names(), ["new", ...others, "marked-older", "marked-newer"]);
    setToday(t, 22);
    assert.deepEqual(names(), ["new", "marked-older", ...others, "marked-newer"]);
    setToday(t, 23);
    assert.deepEqual(names(), ["new", "marked-older", "marked-newer", ...others]);
  });
});

test("marked new words come before the other new words, and the first test removes the mark", () => {
  withRepository((repository, workbookId) => {
    const ids = ["first", "second", "third", "fourth"].map((name) => repository.addEntry(workbookId, name, "meaning").id);
    const tested = repository.addEntry(workbookId, "tested", "meaning").id;
    repository.completePracticeSession(workbookId, [{ entryId: tested, answers: [true], reviewSoon: true }], "2026-10-01");
    const names = () => repository.listPracticeOrder(workbookId).map(({ id }) => repository.getEntry(id)!.vocabulary);
    const marked = repository.setReviewSoon(ids[3], true);
    assert.deepEqual([marked.tier, marked.reviewSoon, marked.nextTestDeadline], ["gray", true, null]);
    repository.setReviewSoon(ids[2], true);
    assert.deepEqual(names(), ["third", "fourth", "first", "second", "tested"]);
    // A test that is shorter than the queue takes the marked words.
    const asked = (mode: "learn" | "review" | "auto") => repository.selectPracticeQuestions(workbookId, { mode, types: ["meaning"], words: 2 }).map(({ entry }) => entry.vocabulary).sort();
    assert.deepEqual([asked("learn"), asked("auto"), asked("review")], [["fourth", "third"], ["fourth", "third"], ["tested"]]);
    repository.setWorkbookDailyGoal(workbookId, 1);
    assert.deepEqual(asked("auto"), ["tested", "third"]);

    const unmarked = repository.setReviewSoon(ids[2], false);
    assert.deepEqual([unmarked.reviewSoon, unmarked.nextTestDeadline], [false, null]);
    assert.deepEqual(names(), ["fourth", "first", "second", "third", "tested"]);
    const learned = repository.completePracticeSession(workbookId, [{ entryId: ids[3], answers: [true] }], "2026-10-02")[0];
    assert.deepEqual([learned.reviewSoon, learned.correctStreak, learned.nextTestDeadline], [false, 1, "2026-10-17"]);
  });
});

test("a new word keeps its mark when it is edited or imported again, since it has no test data to reset", () => {
  withRepository((repository, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    repository.setReviewSoon(entry.id, true);
    assert.equal(repository.updateEntry(entry.id, "word", "edited").reviewSoon, true);
    repository.importEntries(workbookId, [{ vocabulary: "word", meanings: ["imported"], attributes: {}, tagIds: [] }], { preserveTestData: false });
    const imported = repository.getEntry(entry.id)!;
    assert.deepEqual([imported.meaning, imported.reviewSoon], ["imported", true]);
  });
});

test("upgrading from schema 19 keeps learning data and starts with no marks", () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-review-soon-upgrade-"));
  const path = join(directory, "test.db");
  try {
    const db = new DatabaseSync(path);
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 19));
    db.exec(`INSERT INTO workbooks (id, name, vocabulary_kind, vocabulary_label, created_at, updated_at) VALUES (1, 'Old', 'non_language', 'Word', '2026-01-01', '2026-01-01');
      INSERT INTO entries (id, workbook_id, vocabulary, created_at, updated_at) VALUES (1, 1, 'word', '2026-01-01', '2026-01-01');
      INSERT INTO entry_stats VALUES (1, 4, 0, '2026-10-01', '2026-11-30', 1, 2);`);
    db.close();
    const repository = new VocabularyRepository(path);
    try {
      const entry = repository.getEntry(1)!;
      assert.deepEqual([entry.testCount, entry.starred, entry.reviewSoon, entry.nextTestDeadline], [4, true, false, "2026-11-30"]);
    } finally { repository.close(); }
  } finally { rmSync(directory, { recursive: true, force: true }); }
});
