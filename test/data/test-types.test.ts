import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { VocabularyRepository, type WorkbookRow } from "../../src/data/db.js";
import { runSchemaMigrations, SCHEMA_MIGRATIONS } from "../../src/data/schema.js";
import { addCalendarDays } from "../../src/domain/calendar.js";
import type { TestType } from "../../src/domain/questions.js";
import { presetAttributes } from "../support/questions.js";

const DAY = "2026-10-20";

type Fixture = {
  repository: VocabularyRepository; workbook: WorkbookRow;
  /** Adds a word that a sentence can ask for. */
  add(name: string): number;
  /** Saves one test of a word. */
  practice(id: number, type: TestType, ...answers: boolean[]): void;
  /** The types that the next tests of a word can have. */
  nextTypes(id: number, ...types: TestType[]): TestType[];
  history(id: number): Array<[type: string, day: string, wrongAnswers: number]>;
};

function withRepository(run: (fixture: Fixture) => void): void {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-test-types-"));
  const path = join(directory, "test.db");
  const repository = new VocabularyRepository(path);
  const db = new DatabaseSync(path);
  try {
    const workbook = repository.createWorkbook("N4", "日本語", "JP");
    run({
      repository, workbook,
      add: (name) => repository.addEntry(workbook.id, name, "meaning", undefined, presetAttributes(workbook, { example_sentence_1: `これは${name}です。` })).id,
      practice: (id, type, ...answers) => { repository.completePracticeSession(workbook.id, [{ entryId: id, type, answers }], DAY); },
      nextTypes: (id, ...types) => {
        const { isNew } = repository.listPracticeOrder(workbook.id).find((word) => word.id === id)!;
        return [...new Set([0, 0.3, 0.6, 0.9].map((draw) => repository.listPracticeQuestions(workbook.id, [{ id, isNew, draw }], types)[0].type))];
      },
      history: (id) => db.prepare("SELECT test_type, practice_day, wrong_answers FROM entry_test_history WHERE entry_id = ? ORDER BY id").all(id).map((row) => [String(row.test_type), String(row.practice_day), Number(row.wrong_answers)]),
    });
  } finally { db.close(); repository.close(); rmSync(directory, { recursive: true, force: true }); }
}

test("earlier tests become Meaning tests with the last result that is known, and Sentence is on", () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-test-types-"));
  const db = new DatabaseSync(join(directory, "vocab.db"));
  try {
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter(({ version }) => version <= 22));
    db.exec("INSERT INTO workbooks (id, name, vocabulary_kind, vocabulary_label, preset_enabled, created_at, updated_at) VALUES (1, 'N4', 'non_language', 'Word', 0, '', '')");
    const add = (lastTested: string | null, errors: number, streak: number) => {
      const id = Number(db.prepare("INSERT INTO entries (workbook_id, vocabulary, created_at, updated_at) VALUES (1, hex(randomblob(4)), '', '')").run().lastInsertRowid);
      db.prepare("INSERT INTO entry_stats (entry_id, test_count, error_count, last_tested, correct_streak) VALUES (?, ?, ?, ?, ?)").run(id, lastTested ? 3 : 0, errors, lastTested, streak);
      return id;
    };
    const words = {
      new: add(null, 0, 0), right: add("2026-10-20", 0, 0), missed: add("2026-10-19", 2, 0), rightAfterMistakes: add("2026-10-18", 2, 1),
      timestamp: add(new Date(2026, 9, 17, 0, 30).toISOString(), 0, 4), damaged: add("no date", 0, 1),
    };
    runSchemaMigrations(db);
    const rows = db.prepare("SELECT entry_id, test_type, practice_day, wrong_answers FROM entry_test_history ORDER BY id").all().map((row) => Object.values(row));
    assert.deepEqual(rows, [
      [words.timestamp, "meaning", "2026-10-17", 0], [words.rightAfterMistakes, "meaning", "2026-10-18", 0], [words.missed, "meaning", "2026-10-19", 1],
      [words.right, "meaning", "2026-10-20", 0], [words.damaged, "meaning", "no date", 0],
    ]);
    assert.deepEqual({ ...db.prepare("SELECT test_types, test_words FROM workbooks").get() }, { test_types: "meaning,sentence", test_words: 15 });
  } finally { db.close(); rmSync(directory, { recursive: true, force: true }); }
});

test("each test is saved with its type, and the saved ones decide the type of the next one", () => {
  withRepository(({ repository, workbook, add, practice, nextTypes, history }) => {
    const id = add("机");
    assert.deepEqual(nextTypes(id, "meaning", "sentence"), ["meaning"]);
    practice(id, "meaning", false, true);
    assert.deepEqual(nextTypes(id, "meaning", "sentence"), ["sentence"]); // It was not asked yet, so it comes before the missed one.
    practice(id, "sentence", false, false, true);
    practice(id, "meaning", true);
    assert.deepEqual(nextTypes(id, "meaning", "sentence"), ["sentence"]); // Still missed, although the word was right since.
    practice(id, "sentence", true);
    assert.deepEqual(nextTypes(id, "meaning", "sentence"), ["meaning"]); // Both are right, and this one was longer ago.
    assert.deepEqual(history(id), [["meaning", DAY, 1], ["sentence", DAY, 2], ["meaning", DAY, 0], ["sentence", DAY, 0]]);
    // A word that starts again is asked like a new one, and a deleted word leaves nothing behind.
    repository.importEntries(workbook.id, [{ vocabulary: "机", meanings: ["desk"], attributes: repository.getEntry(id)!.attributes, tagIds: [] }], { preserveTestData: false });
    assert.deepEqual([repository.getEntry(id)!.testCount, history(id), nextTypes(id, "meaning", "sentence")], [0, [], ["meaning"]]);
    practice(id, "meaning", true);
    repository.deleteEntry(id);
    assert.deepEqual(history(id), []);
  });
});

test("a test asks its words in random order, once each", () => {
  withRepository(({ repository, workbook, add }) => {
    const ids = Array.from({ length: 12 }, (_, index) => add(`word-${index}`));
    const orders = Array.from({ length: 5 }, () => repository.selectPracticeQuestions(workbook.id, { types: ["meaning"], words: 12 }).map(({ entry }) => entry.id));
    for (const order of orders) assert.deepEqual([...order].sort((a, b) => a - b), ids);
    assert.ok(new Set(orders.map(String)).size > 1);
    assert.equal(repository.selectPracticeQuestions(workbook.id, { types: ["meaning"], words: 5 }).length, 5);
  });
});

test("the types of one test can be others than the saved ones, and new words wait for one with Meaning", () => {
  withRepository(({ repository, workbook, add, practice }) => {
    const [tested, other, fresh] = ["机", "椅子", "本"].map(add);
    for (const id of [tested, other]) practice(id, "meaning", true);
    const asked = (words: number, ...types: TestType[]) => Object.fromEntries(repository.selectPracticeQuestions(workbook.id, { types, words }).map(({ entry, type }) => [entry.id, type]));
    assert.deepEqual(asked(3, "meaning"), { [tested]: "meaning", [other]: "meaning", [fresh]: "meaning" });
    assert.deepEqual(asked(1, "meaning", "sentence"), { [fresh]: "meaning" }); // New words come first.
    assert.deepEqual(asked(3, "sentence"), { [tested]: "sentence", [other]: "sentence" });
    assert.equal(Object.keys(asked(1, "sentence")).length, 1);
    assert.deepEqual(repository.listPracticeOrder(workbook.id).map(({ id, isNew }) => [id, isNew]).sort(([a], [b]) => Number(a) - Number(b)), [[tested, false], [other, false], [fresh, true]]);
    assert.deepEqual(repository.getWorkbook(workbook.id)!.testSettings.types, ["meaning", "sentence"]);
  });
});

test("a word right 5 times in a row waits 60 days only when it was right in every type that is on", () => {
  withRepository(({ repository, workbook, add, practice }) => {
    const waits = (id: number) => [15, 30, 60].find((days) => repository.getEntry(id)!.nextTestDeadline === addCalendarDays(DAY, days));
    const setTypes = (...types: TestType[]) => repository.updateWorkbookSettingsSections(workbook.id, { test: { types, words: 15 } });
    /** The wait that a word gets when it loses its star, which is counted from its last test. */
    const unstarred = (id: number) => { repository.setStarred(id, true); repository.setStarred(id, false); return waits(id); };
    const [meaningOnly, both] = ["机", "椅子"].map(add);
    for (let session = 0; session < 5; session++) practice(meaningOnly, "meaning", true);
    assert.equal(waits(meaningOnly), 30); // Its sentence was never asked.
    practice(meaningOnly, "sentence", true);
    assert.equal(waits(meaningOnly), 60);

    practice(both, "sentence", false, true);
    for (let session = 0; session < 5; session++) practice(both, "meaning", true);
    repository.decreasePriority(both);
    assert.equal(unstarred(both), 30); // Missed in the sentence, and not right in it since.
    setTypes("meaning");
    assert.equal(waits(both), 30); // Turning a type off changes nothing for words until they are tested or marked again.
    assert.equal(unstarred(both), 60);
    setTypes("meaning", "sentence");
    repository.updateWorkbookSettingsSections(workbook.id, { longerWaits: false });
    assert.deepEqual([waits(meaningOnly), waits(both)], [15, 15]);
    repository.updateWorkbookSettingsSections(workbook.id, { longerWaits: true });
    assert.deepEqual([waits(meaningOnly), waits(both)], [60, 30]);
  });
});

test("a workbook's scores count each word once per test, by type and day", () => {
  withRepository(({ repository, workbook, add, practice }) => {
    const other = repository.createWorkbook("Other", "日本語", "JP").id;
    const [desk, chair] = ["机", "椅子"].map(add);
    const save = (day: string, type: TestType, answers: boolean[], id = desk, book = workbook.id) => repository.completePracticeSession(book, [{ entryId: id, type, answers }], day);
    save("2026-10-01", "meaning", [false, true]);
    save("2026-10-02", "meaning", [true]);
    save("2026-10-20", "meaning", [false, false, true]);
    save("2026-10-20", "meaning", [true], chair);
    save("2026-10-21", "sentence", [true]);
    save("2026-10-20", "meaning", [true], repository.addEntry(other, "本", "book").id, other);
    assert.deepEqual(repository.listTypeScores(workbook.id, "2026-10-02", "2026-10-20"), [{ type: "meaning", right: 2, total: 3 }]);
    assert.deepEqual(repository.listTypeScores(workbook.id, "2026-10-01", "2026-10-31"), [{ type: "meaning", right: 2, total: 4 }, { type: "sentence", right: 1, total: 1 }]);
    assert.deepEqual(repository.listTypeScores(workbook.id, "2026-11-01", "2026-11-30"), []);
    assert.deepEqual(repository.listTypeResults(desk), [{ type: "meaning", right: false }, { type: "sentence", right: true }]);
    practice(chair, "sentence", false, true);
    assert.deepEqual(repository.listTypeResults(chair), [{ type: "meaning", right: true }, { type: "sentence", right: false }]);
  });
});

test("the test settings are saved for one workbook, and must leave something to ask", () => {
  withRepository(({ repository, workbook }) => {
    const other = repository.createWorkbook("Other").id;
    const settings = (id: number) => repository.getWorkbook(id)!.testSettings;
    const save = (types: string[], words: number) => repository.updateWorkbookSettingsSections(workbook.id, { test: { types: types as TestType[], words } });
    assert.deepEqual(settings(workbook.id), { types: ["meaning", "sentence"], words: 15 });
    save(["sentence"], 30);
    assert.deepEqual([settings(workbook.id), settings(other)], [{ types: ["sentence"], words: 30 }, { types: ["meaning", "sentence"], words: 15 }]);
    save(["sentence", "meaning"], 5);
    assert.deepEqual(settings(workbook.id), { types: ["meaning", "sentence"], words: 5 });
    for (const types of [[], ["meaning", "singing"]]) assert.throws(() => save(types, 15), /At least one test type/);
    for (const words of [0, -1, 1.5, Number.NaN]) assert.throws(() => save(["meaning"], words), /positive whole number/);
    assert.deepEqual(settings(workbook.id), { types: ["meaning", "sentence"], words: 5 });
  });
});
