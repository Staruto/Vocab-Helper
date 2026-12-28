import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { runSchemaMigrations, SCHEMA_MIGRATIONS } from "../../src/data/schema.js";

function withRepository(run: (repository: VocabularyRepository, db: DatabaseSync, workbookId: number) => void): void {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-blue-"));
  const path = join(directory, "test.db");
  const repository = new VocabularyRepository(path);
  const db = new DatabaseSync(path);
  try { run(repository, db, repository.createWorkbook("Blue").id); }
  finally { db.close(); repository.close(); rmSync(directory, { recursive: true, force: true }); }
}

test("only tested entries with no errors join, and joining or leaving reschedules from the last test", () => {
  withRepository((repository, _db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = (answers: boolean[], day: string) => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers }], day)[0];
    assert.throws(() => repository.setBlueTier(entry.id, true), /Only tested words/);
    practice([false, true], "2026-10-01");
    assert.throws(() => repository.setBlueTier(entry.id, true), /Only tested words/);
    practice([true], "2026-10-02");
    const blue = repository.setBlueTier(entry.id, true);
    assert.equal(blue.tier, "blue");
    assert.equal(blue.nextTestDeadline, "2026-12-01");
    assert.deepEqual(repository.setBlueTier(entry.id, true), blue);
    const green = repository.setBlueTier(entry.id, false);
    assert.equal(green.tier, "green");
    assert.equal(green.nextTestDeadline, "2026-10-17");
  });
});

test("a correct answer keeps the blue tier for 60 days, and a mistake removes it for good", () => {
  withRepository((repository, _db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = (answers: boolean[], day: string) => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers }], day)[0];
    practice([true], "2026-10-01");
    repository.setBlueTier(entry.id, true);
    const kept = practice([true], "2026-10-25");
    assert.equal(kept.tier, "blue");
    assert.equal(kept.nextTestDeadline, "2026-12-24");
    const missed = practice([false, true], "2026-12-24");
    assert.equal(missed.tier, "yellow");
    assert.equal(missed.nextTestDeadline, "2026-12-31");
    const recovered = practice([true], "2026-12-31");
    assert.equal(recovered.errorCount, 0);
    assert.equal(recovered.tier, "green");
    assert.equal(recovered.nextTestDeadline, "2027-01-15");
    assert.equal(repository.setBlueTier(entry.id, true).tier, "blue");
    assert.equal(repository.increasePriority(entry.id).tier, "yellow");
    assert.equal(repository.decreasePriority(entry.id).tier, "green");
  });
});

test("edits keep or reset the blue tier with the test data", () => {
  withRepository((repository, _db, workbookId) => {
    const entry = repository.addEntry(workbookId, "word", "meaning");
    const practice = () => repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers: [true] }], "2026-10-01")[0];
    practice();
    repository.setBlueTier(entry.id, true);
    assert.equal(repository.updateEntry(entry.id, "word", "edited", undefined, {}, [], { preserveTestData: true }).tier, "blue");
    assert.equal(repository.updateEntry(entry.id, "word", "reset").tier, "gray");
    assert.equal(practice().tier, "green");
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

test("blue entries that are not due are picked last, and due ones compete normally", (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 25, 12) });
  withRepository((repository, _db, workbookId) => {
    const add = (name: string, day: string, blue: boolean) => {
      const entry = repository.addEntry(workbookId, name, "meaning");
      repository.completePracticeSession(workbookId, [{ entryId: entry.id, answers: [true] }], day);
      if (blue) repository.setBlueTier(entry.id, true);
    };
    for (let index = 0; index < 5; index++) add(`blue-${index}`, "2026-10-01", true);
    add("green-future", "2026-10-20", false);
    add("blue-due", "2026-08-01", true);
    const names = repository.selectPracticeCandidates(workbookId, 15).map((entry) => entry.vocabulary);
    assert.deepEqual(names.slice(0, 2), ["blue-due", "green-future"]);
    assert.equal(names.length, 7);
  });
});

test("upgrading from schema 16 keeps learning data and starts with no blue entries", () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-blue-upgrade-"));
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
      assert.deepEqual([entry.testCount, entry.tier, entry.lastTested, entry.nextTestDeadline], [4, "green", "2026-10-01", "2026-10-16"]);
    } finally { repository.close(); }
  } finally { rmSync(directory, { recursive: true, force: true }); }
});
