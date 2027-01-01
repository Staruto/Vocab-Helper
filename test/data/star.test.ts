import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { runSchemaMigrations, SCHEMA_MIGRATIONS } from "../../src/data/schema.js";

function withRepository(run: (repository: VocabularyRepository, db: DatabaseSync, workbookId: number) => void): void {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-star-"));
  const path = join(directory, "test.db");
  const repository = new VocabularyRepository(path);
  const db = new DatabaseSync(path);
  try { run(repository, db, repository.createWorkbook("Stars").id); }
  finally { db.close(); repository.close(); rmSync(directory, { recursive: true, force: true }); }
}

test("only tested entries with no errors can be starred, and changing the star reschedules from the last test", () => {
  withRepository((repository, _db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = (answers: boolean[], day: string) => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers }], day)[0];
    assert.throws(() => repository.setStarred(entry.id, true), /Only tested words/);
    practice([false, true], "2026-10-01");
    assert.throws(() => repository.setStarred(entry.id, true), /Only tested words/);
    practice([true], "2026-10-02");
    const starred = repository.setStarred(entry.id, true);
    assert.equal(starred.tier, "green");
    assert.equal(starred.starred, true);
    assert.equal(starred.nextTestDeadline, "2026-12-01");
    assert.deepEqual(repository.setStarred(entry.id, true), starred);
    const plain = repository.setStarred(entry.id, false);
    assert.equal(plain.starred, false);
    assert.equal(plain.nextTestDeadline, "2026-10-17");
  });
});

test("a correct answer keeps the star for 60 days, and a mistake removes it for good", () => {
  withRepository((repository, _db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = (answers: boolean[], day: string) => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers }], day)[0];
    practice([true], "2026-10-01");
    repository.setStarred(entry.id, true);
    const kept = practice([true], "2026-10-25");
    assert.equal(kept.starred, true);
    assert.equal(kept.nextTestDeadline, "2026-12-24");
    const missed = practice([false, true], "2026-12-24");
    assert.equal(missed.tier, "yellow");
    assert.equal(missed.starred, false);
    assert.equal(missed.nextTestDeadline, "2026-12-31");
    const recovered = practice([true], "2026-12-31");
    assert.equal(recovered.errorCount, 0);
    assert.equal(recovered.starred, false);
    assert.equal(recovered.nextTestDeadline, "2027-01-15");
    assert.equal(repository.setStarred(entry.id, true).starred, true);
    assert.equal(repository.increasePriority(entry.id).starred, false);
    assert.equal(repository.decreasePriority(entry.id).starred, false);
  });
});

test("a session can add or remove a star, but never on a word with errors", () => {
  withRepository((repository, _db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = (answers: boolean[], starred: boolean, day: string) => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers, starred }], day)[0];
    const added = practice([true], true, "2026-10-01");
    assert.deepEqual([added.starred, added.nextTestDeadline], [true, "2026-11-30"]);
    const removed = practice([true], false, "2026-10-02");
    assert.deepEqual([removed.starred, removed.nextTestDeadline], [false, "2026-10-17"]);
    assert.equal(practice([false, true], true, "2026-10-03").starred, false);
  });
});

test("edits keep or reset the star with the test data", () => {
  withRepository((repository, _db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = () => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers: [true] }], "2026-10-01")[0];
    practice();
    repository.setStarred(entry.id, true);
    assert.equal(repository.updateEntry(entry.id, "word", "edited", undefined, {}, [], { preserveTestData: true }).starred, true);
    assert.equal(repository.updateEntry(entry.id, "word", "reset").starred, false);
    assert.equal(practice().starred, false);
  });
});

test("the correct streak counts sessions answered correctly on the first try", () => {
  withRepository((repository, db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const streak = () => (db.prepare("SELECT correct_streak AS streak FROM entry_stats WHERE entry_id = ?").get(entry.id) as { streak: number }).streak;
    const seen = [[true], [true], [false, true], [true]].map((answers, index) => {
      repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers }], `2026-10-0${index + 1}`);
      return streak();
    });
    assert.deepEqual(seen, [1, 2, 0, 1]);
    repository.updateEntry(entry.id, "word", "reset");
    assert.equal(streak(), 0);
  });
});

test("a word without errors counts as answered correctly once, even when no streak was recorded", () => {
  withRepository((repository, db, workbookId) => {
    const add = (name: string, answers?: boolean[]) => {
      const { id } = repository.addEntry(workbookId, name, "meaning");
      if (answers) repository.completePracticeSession(workbookId, [{ entryId: id, answers }], "2026-10-01");
      return id;
    };
    const green = add("green", [true]); const yellow = add("yellow", [false, true]); const untested = add("untested");
    db.exec("UPDATE entry_stats SET correct_streak = 0"); // As left by the upgrade that added streaks.
    assert.deepEqual([green, yellow, untested].map((id) => repository.getEntry(id)!.correctStreak), [1, 0, 0]);
    const [saved] = repository.completePracticeSession(workbookId, [{ entryId: green, answers: [true] }], "2026-10-16");
    assert.equal(saved.correctStreak, 2);
  });
});

test("starred entries that are not due are picked last, and due ones compete normally", (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 25, 12) });
  withRepository((repository, _db, workbookId) => {
    const add = (name: string, day: string, starred: boolean) => {
      const entry = repository.addEntry(workbookId, name, "meaning");
      repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers: [true] }], day);
      if (starred) repository.setStarred(entry.id, true);
    };
    for (let index = 0; index < 5; index++) add(`starred-${index}`, "2026-10-01", true);
    add("plain-future", "2026-10-20", false);
    add("starred-due", "2026-08-01", true);
    const names = repository.listPracticeOrder(workbookId).map(({ id }) => repository.getEntry(id)!.vocabulary);
    assert.deepEqual(names.slice(0, 2), ["starred-due", "plain-future"]);
    assert.equal(names.length, 7);
  });
});

test("upgrading from schema 16 keeps learning data and starts with no stars", () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-star-upgrade-"));
  const path = join(directory, "test.db");
  try {
    const db = new DatabaseSync(path);
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 16));
    db.exec(`INSERT INTO workbooks (id, name, vocabulary_kind, vocabulary_label, created_at, updated_at) VALUES (1, 'Old', 'non_language', 'Word', '2026-01-01', '2026-01-01');
      INSERT INTO workbook_fields (workbook_id, field_key, role, position, label) VALUES (1, 'meaning_1', 'meaning', 1, 'Meaning');
      INSERT INTO entries (id, workbook_id, vocabulary, created_at, updated_at) VALUES (1, 1, 'word', '2026-01-01', '2026-01-01');
      INSERT INTO entry_stats VALUES (1, 4, 0, '2026-10-01', '2026-10-16');`);
    db.close();
    const repository = new VocabularyRepository(path);
    try {
      const entry = repository.getEntry(1)!;
      assert.deepEqual([entry.testCount, entry.starred, entry.lastTested, entry.nextTestDeadline], [4, false, "2026-10-01", "2026-10-16"]);
    } finally { repository.close(); }
  } finally { rmSync(directory, { recursive: true, force: true }); }
});

test("words in the blue tier of schema 17 keep it as a star", () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-star-rename-"));
  const path = join(directory, "test.db");
  try {
    const db = new DatabaseSync(path);
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 17));
    db.exec(`INSERT INTO workbooks (id, name, vocabulary_kind, vocabulary_label, created_at, updated_at) VALUES (1, 'Old', 'non_language', 'Word', '2026-01-01', '2026-01-01');
      INSERT INTO entries (id, workbook_id, vocabulary, created_at, updated_at) VALUES (1, 1, 'word', '2026-01-01', '2026-01-01');
      INSERT INTO entry_stats VALUES (1, 4, 0, '2026-10-01', '2026-11-30', 1, 2);`);
    db.close();
    const repository = new VocabularyRepository(path);
    try {
      const entry = repository.getEntry(1)!;
      assert.deepEqual([entry.tier, entry.starred, entry.nextTestDeadline], ["green", true, "2026-11-30"]);
    } finally { repository.close(); }
  } finally { rmSync(directory, { recursive: true, force: true }); }
});
