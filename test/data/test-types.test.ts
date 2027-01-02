import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { VocabularyRepository, type WorkbookRow } from "../../src/data/db.js";
import { runSchemaMigrations, SCHEMA_MIGRATIONS } from "../../src/data/schema.js";
import { addCalendarDays } from "../../src/domain/calendar.js";
import type { TestMode, TestType } from "../../src/domain/questions.js";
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
    assert.deepEqual({ ...db.prepare("SELECT test_mode, test_types, test_words FROM workbooks").get() }, { test_mode: "learn", test_types: "meaning,sentence", test_words: 15 });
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
    const orders = Array.from({ length: 5 }, () => repository.selectPracticeQuestions(workbook.id, { mode: "learn", types: ["meaning"], words: 12 }).map(({ entry }) => entry.id));
    for (const order of orders) assert.deepEqual([...order].sort((a, b) => a - b), ids);
    assert.ok(new Set(orders.map(String)).size > 1);
    assert.equal(repository.selectPracticeQuestions(workbook.id, { mode: "learn", types: ["meaning"], words: 5 }).length, 5);
  });
});

test("a Learn test takes new words in the order they were added", () => {
  withRepository(({ repository, workbook, add, practice }) => {
    const [first, second, third, fourth, fifth] = Array.from({ length: 5 }, (_, index) => add(`word-${index}`));
    const taken = (words: number) => repository.selectPracticeQuestions(workbook.id, { mode: "learn", types: ["meaning"], words }).map(({ entry }) => entry.id).sort((a, b) => a - b);
    practice(second, "meaning", true);
    assert.deepEqual(repository.listPracticeOrder(workbook.id).map(({ id }) => id), [first, third, fourth, fifth, second]);
    assert.deepEqual(taken(2), [first, third]);
    for (const id of [first, third]) practice(id, "meaning", false, true);
    assert.deepEqual(taken(2), [fourth, fifth]);
  });
});

test("Auto takes as many new words a day as the daily goal, and then only reviews", (t) => {
  const setToday = (day: number) => t.mock.timers.setTime(new Date(2026, 9, day, 12).getTime());
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 20, 12) });
  withRepository(({ repository, workbook, add }) => {
    const old = ["a", "b", "c", "d"].map(add);
    repository.completePracticeSession(workbook.id, old.map((entryId) => ({ entryId, answers: [true] })), "2026-10-01");
    const fresh = Array.from({ length: 9 }, (_, index) => add(`new-${index}`));
    /** Takes a whole test of 3 words, and tells which new words it had. */
    const test = (mode: TestMode): number[] => {
      const ids = repository.selectPracticeQuestions(workbook.id, { mode, types: ["meaning"], words: 3 }).map(({ entry }) => entry.id);
      assert.equal(ids.length, 3); // Reviews fill up what the new words leave.
      const taken = ids.filter((id) => repository.getEntry(id)!.lastTested === null).sort((a, b) => a - b);
      repository.completePracticeSession(workbook.id, ids.map((entryId) => ({ entryId, answers: [false, true] })), `2026-10-${new Date().getDate()}`);
      return taken.map((id) => fresh.indexOf(id));
    };
    repository.setWorkbookDailyGoal(workbook.id, 4);
    assert.deepEqual([test("auto"), test("auto"), test("auto")], [[0, 1, 2], [3], []]);
    assert.equal(repository.countLearnedToday(workbook.id), 4); // Not the reviews.
    setToday(21);
    assert.equal(repository.countLearnedToday(workbook.id), 0);
    assert.deepEqual([test("review"), test("learn"), test("auto"), test("auto")], [[], [4, 5, 6], [7], []]); // New words of a Learn test count too.
    repository.setWorkbookDailyGoal(workbook.id, null);
    assert.deepEqual(test("auto"), [8]); // Without a goal, like Learn.
  });
});

test("workbooks keep their mode when Auto is added", () => {
  const db = new DatabaseSync(":memory:");
  try {
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter(({ version }) => version <= 25));
    for (const mode of ["learn", "review"]) db.prepare("INSERT INTO workbooks (name, vocabulary_kind, vocabulary_label, preset_enabled, created_at, updated_at, test_mode) VALUES (?, 'non_language', 'Word', 0, '', '', ?)").run(mode, mode);
    runSchemaMigrations(db);
    assert.deepEqual(db.prepare("SELECT name, test_mode FROM workbooks ORDER BY id").all().map((row) => Object.values(row)), [["learn", "learn"], ["review", "review"]]);
    db.exec("UPDATE workbooks SET test_mode = 'auto'");
    assert.throws(() => db.exec("UPDATE workbooks SET test_mode = 'relax'"), /CHECK/);
  } finally { db.close(); }
});

test("the types of one test can be others than the saved ones, and only its mode leaves new words out", () => {
  withRepository(({ repository, workbook, add, practice }) => {
    const [tested, other, fresh] = ["机", "椅子", "本"].map(add);
    for (const id of [tested, other]) practice(id, "meaning", true);
    const asked = (mode: TestMode, words: number, ...types: TestType[]) => Object.fromEntries(repository.selectPracticeQuestions(workbook.id, { mode, types, words }).map(({ entry, type }) => [entry.id, type]));
    assert.deepEqual(asked("learn", 3, "meaning"), { [tested]: "meaning", [other]: "meaning", [fresh]: "meaning" });
    assert.deepEqual(asked("learn", 1, "meaning", "sentence"), { [fresh]: "meaning" }); // New words come first.
    assert.deepEqual(asked("learn", 3, "sentence"), { [tested]: "sentence", [other]: "sentence", [fresh]: "meaning" }); // They start with their meaning in any case.
    assert.deepEqual(asked("review", 3, "sentence"), { [tested]: "sentence", [other]: "sentence" });
    assert.deepEqual(asked("review", 3, "meaning"), { [tested]: "meaning", [other]: "meaning" });
    assert.deepEqual(repository.listPracticeOrder(workbook.id).map(({ id, isNew }) => [id, isNew]).sort(([a], [b]) => Number(a) - Number(b)), [[tested, false], [other, false], [fresh, true]]);
    assert.deepEqual(repository.getWorkbook(workbook.id)!.testSettings, { mode: "learn", types: ["meaning", "sentence"], words: 15 });
  });
});

test("only right answers in a row decide how long a word waits, whatever types they had", () => {
  withRepository(({ repository, add, practice }) => {
    const id = add("机");
    practice(id, "sentence", false, true);
    const waits = (["meaning", "meaning", "listening", "meaning", "meaning"] as const).map((type) => {
      practice(id, type, true);
      return [15, 30, 60].find((days) => repository.getEntry(id)!.nextTestDeadline === addCalendarDays(DAY, days));
    });
    assert.deepEqual(waits, [15, 15, 30, 30, 60]); // The sentence is still missed.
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
    const save = (mode: string, types: string[], words: number) => repository.updateWorkbookSettingsSections(workbook.id, { test: { mode: mode as TestMode, types: types as TestType[], words } });
    assert.deepEqual(settings(workbook.id), { mode: "learn", types: ["meaning", "sentence"], words: 15 });
    save("review", ["sentence"], 30);
    assert.deepEqual([settings(workbook.id), settings(other)], [{ mode: "review", types: ["sentence"], words: 30 }, { mode: "learn", types: ["meaning", "sentence"], words: 15 }]);
    save("learn", ["sentence", "meaning"], 5);
    assert.deepEqual(settings(workbook.id), { mode: "learn", types: ["meaning", "sentence"], words: 5 });
    for (const types of [[], ["meaning", "singing"]]) assert.throws(() => save("learn", types, 15), /At least one test type/);
    for (const words of [0, -1, 1.5, Number.NaN]) assert.throws(() => save("learn", ["meaning"], words), /positive whole number/);
    assert.throws(() => save("relax", ["meaning"], 15), /Learn, Review, or Auto/);
    assert.deepEqual(settings(workbook.id), { mode: "learn", types: ["meaning", "sentence"], words: 5 });
  });
});
