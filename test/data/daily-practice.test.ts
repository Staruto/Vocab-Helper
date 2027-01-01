import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { VocabularyBackend } from "../../src/data/backend.js";
import { localCalendarDay } from "../../src/domain/calendar.js";
import { VocabularyRepository } from "../../src/data/db.js";
import { createOrchestrationController } from "../../src/state/ink-orchestration.js";
import { createOrchestrationCapabilities } from "../../src/state/orchestration-runner.js";
import { createInitialState } from "../../src/state/orchestration.js";
import { assertDatabaseIntegrity, runSchemaMigrations, SCHEMA_MIGRATIONS } from "../../src/data/schema.js";
import { buildWorkbookProgress, parseDailyGoalInput, reviewSummary, workbookDetail, workbookMenuLayout } from "../../src/ui/display/workbook-display.js";
import { meaningQuestion } from "../support/questions.js";

function fixture() {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-daily-"));
  return { path: join(directory, "test.db"), cleanup: () => rmSync(directory, { recursive: true, force: true }) };
}

test("schema 5 upgrades without reconstructing daily history and remains idempotent", () => {
  const temp = fixture();
  const db = new DatabaseSync(temp.path);
  try {
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 5));
    db.exec(`INSERT INTO workbooks (name, vocabulary_kind, vocabulary_label, created_at, updated_at)
      VALUES ('Existing', 'non_language', 'Vocabulary', '2026-01-01', '2026-01-01');
      INSERT INTO entries (workbook_id, vocabulary, created_at, updated_at) VALUES (1, 'word', '2026-01-01', '2026-01-01');
      INSERT INTO entry_stats (entry_id, test_count, error_count, last_tested, next_test_deadline)
      VALUES (1, 12, 2, '2026-10-25', '2026-10-29');`);
    // Later schemas add columns, so compare the ones that schema 5 had.
    const readStats = () => db.prepare("SELECT entry_id, test_count, error_count, last_tested, next_test_deadline FROM entry_stats").all();
    const before = readStats();
    const repository = new VocabularyRepository(temp.path);
    try {
      repository.initialize();
      assert.equal(repository.getWorkbook(1)?.dailyGoal, null);
      assert.equal(repository.getWorkbook(1)?.todayPracticeCount, 0);
      assert.deepEqual(readStats(), before);
      assert.equal(db.prepare("SELECT COUNT(*) AS n FROM workbook_daily_practice").get()?.n, 0);
      assertDatabaseIntegrity(db);
    } finally { repository.close(); }
  } finally { db.close(); temp.cleanup(); }
});

test("goals validate, stay workbook-specific, persist, and clear through the backend", () => {
  const temp = fixture();
  let backend = new VocabularyBackend(temp.path);
  try {
    const first = backend.createWorkbook("First");
    const second = backend.createWorkbook("Second");
    assert.equal(first.dailyGoal, null);
    assert.equal(first.todayPracticeCount, 0);
    assert.equal(backend.setWorkbookDailyGoal(first.id, 15).dailyGoal, 15);
    for (const goal of [0, -1, 1.5, NaN, Infinity, Number.MAX_SAFE_INTEGER + 1]) {
      assert.throws(() => backend.setWorkbookDailyGoal(first.id, goal), /positive whole number/);
    }
    assert.equal(backend.getWorkbook(first.id)?.dailyGoal, 15);
    assert.equal(backend.getWorkbook(second.id)?.dailyGoal, null);
    assert.throws(() => backend.setWorkbookDailyGoal(9999, 15), /not found/);
    backend.close();
    backend = new VocabularyBackend(temp.path);
    assert.equal(backend.getWorkbook(first.id)?.dailyGoal, 15);
    assert.equal(backend.setWorkbookDailyGoal(first.id, 25).dailyGoal, 25);
    assert.equal(backend.setWorkbookDailyGoal(first.id, null).dailyGoal, null);
    backend.close();
    backend = new VocabularyBackend(temp.path);
    assert.equal(backend.getWorkbook(first.id)?.dailyGoal, null);
  } finally { backend.close(); temp.cleanup(); }
});

test("daily totals count session words, survive entry changes, and reset by local day", (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 25, 12) });
  const temp = fixture();
  let repository = new VocabularyRepository(temp.path);
  const db = new DatabaseSync(temp.path);
  try {
    const workbook = repository.createWorkbook("Daily");
    const other = repository.createWorkbook("Other");
    const first = repository.addEntry(workbook.id, "first", "meaning");
    const second = repository.addEntry(workbook.id, "second", "meaning");
    repository.completePracticeSession(workbook.id, [{ entryId: first.id, answers: [false, false, true] }, { entryId: second.id, answers: [true] }], "2026-10-25");
    repository.completePracticeSession(workbook.id, [{ entryId: first.id, answers: [true] }], "2026-10-25");
    repository.completePracticeSession(workbook.id, [], "2026-10-25");
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 3);
    assert.equal(repository.listWorkbooks()[0].todayPracticeCount, 3);
    assert.equal(repository.getWorkbook(other.id)?.todayPracticeCount, 0);
    repository.increasePriority(first.id);
    repository.decreasePriority(first.id);
    repository.updateEntry(first.id, "updated", "meaning");
    repository.importEntries(workbook.id, [{ vocabulary: "second", meanings: ["changed"], attributes: {}, tagIds: [] }]);
    repository.deleteEntry(first.id);
    repository.deleteEntry(second.id);
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 3);
    assert.equal(repository.getWorkbook(workbook.id)?.wordCount, 0);
    repository.close();
    repository = new VocabularyRepository(temp.path);
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 3);
    t.mock.timers.tick(24 * 60 * 60 * 1000);
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 0);
    assert.equal(repository.listWorkbooks()[0].todayPracticeCount, 0);
    const next = repository.addEntry(workbook.id, "next", "meaning");
    repository.completePracticeSession(workbook.id, [{ entryId: next.id, answers: [true] }], localCalendarDay());
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 1);
    assert.deepEqual(db.prepare("SELECT practice_count FROM workbook_daily_practice ORDER BY practice_day").all().map((row) => row.practice_count), [3, 1]);
    repository.deleteWorkbook(workbook.id);
    assert.equal(db.prepare("SELECT COUNT(*) AS n FROM workbook_daily_practice").get()?.n, 0);
    assertDatabaseIntegrity(db);
  } finally { db.close(); repository.close(); temp.cleanup(); }
});

test("cancelled practice adds nothing; sessions crossing midnight count on completion", async (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 25, 23, 59) });
  const repository = new VocabularyRepository(":memory:");
  const workbook = repository.createWorkbook("Midnight");
  const entry = repository.addEntry(workbook.id, "word", "meaning");
  const controller = createOrchestrationController(createInitialState(workbook), createOrchestrationCapabilities(repository), () => {});
  try {
    await controller.dispatch({ type: "practiceStarted", questions: [entry].map(meaningQuestion) });
    await controller.dispatch({ type: "practiceAnswerSubmitted", answer: "wrong" });
    await controller.dispatch({ type: "practiceCancelled" });
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 0);
    await controller.dispatch({ type: "practiceStarted", questions: [entry].map(meaningQuestion) });
    await controller.dispatch({ type: "practiceAnswerSubmitted", answer: "word" });
    t.mock.timers.tick(120_000);
    await controller.dispatch({ type: "practiceContinued" });
    assert.equal(controller.getState().practice.phase, "done");
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 1);
    t.mock.timers.setTime(new Date(2026, 9, 25, 23, 59).getTime());
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 0);
  } finally { controller.dispose(); repository.close(); }
});

test("a failure writing daily totals rolls back entry stats and retry counts once", (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 25, 12) });
  const temp = fixture();
  const repository = new VocabularyRepository(temp.path);
  const db = new DatabaseSync(temp.path);
  try {
    const workbook = repository.createWorkbook("Atomic");
    const entry = repository.addEntry(workbook.id, "word", "meaning");
    const results = [{ entryId: entry.id, answers: [false, true] }];
    db.exec("CREATE TRIGGER reject_daily BEFORE INSERT ON workbook_daily_practice BEGIN SELECT RAISE(ABORT, 'daily save failed'); END");
    assert.throws(() => repository.completePracticeSession(workbook.id, results, "2026-10-25"), /daily save failed/);
    assert.deepEqual(repository.getEntry(entry.id), entry);
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 0);
    db.exec("DROP TRIGGER reject_daily");
    repository.completePracticeSession(workbook.id, results, "2026-10-25");
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 1);
    assert.equal(repository.getEntry(entry.id)?.testCount, 2);
    assert.throws(() => repository.completePracticeSession(workbook.id, [{ entryId: entry.id, answers: [false] }], "2026-10-25"), /correct answer/);
    assert.equal(repository.getWorkbook(workbook.id)?.todayPracticeCount, 1);
  } finally { db.close(); repository.close(); temp.cleanup(); }
});

test("goal editor accepts decimal digits or blank and rejects invalid input", () => {
  assert.equal(parseDailyGoalInput(""), null);
  assert.equal(parseDailyGoalInput("   "), null);
  assert.equal(parseDailyGoalInput(" 15 "), 15);
  assert.equal(parseDailyGoalInput("001"), 1);
  assert.equal(parseDailyGoalInput(String(Number.MAX_SAFE_INTEGER)), Number.MAX_SAFE_INTEGER);
  for (const value of ["0", "-1", "1.5", "1e2", "0x10", "NaN", "Infinity", "words", "9007199254740992"]) {
    assert.throws(() => parseDailyGoalInput(value), /positive whole number/);
  }
});

test("workbook progress labels retain counts and share goal colors and bars", () => {
  const cases = [
    { count: 0, goal: 15, label: "Today 0/15", bar: "──────────", color: "#777777" },
    { count: 8, goal: 15, label: "Today 8/15", bar: "━━━━━─────", color: "#e5c65f" },
    { count: 15, goal: 15, label: "Today 15/15", bar: "━━━━━━━━━━", color: "green" },
    { count: 20, goal: 15, label: "Today 20/15", bar: "━━━━━━━━━━", color: "green" },
    { count: 0, goal: null, label: "Today 0 words", bar: "          ", color: "#777777" },
    { count: 8, goal: null, label: "Today 8 words", bar: "          ", color: "green" },
  ];
  for (const { count, goal, label, bar, color } of cases) {
    assert.deepEqual(buildWorkbookProgress({ todayPracticeCount: count, dailyGoal: goal }), { label, bar, color });
  }
});

test("the menu counts words due for review and words never tested", (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: new Date(2026, 9, 5, 12) });
  const temp = fixture();
  const repository = new VocabularyRepository(temp.path);
  const db = new DatabaseSync(temp.path);
  try {
    const workbook = repository.createWorkbook("Reviews");
    repository.createWorkbook("Empty");
    const [missed, known, soon] = ["missed", "known", "soon", "new"].map((word) => repository.addEntry(workbook.id, word, "meaning"));
    const counts = () => repository.listWorkbooks().map(({ wordCount, dueCount, newCount }) => [wordCount, dueCount, newCount]);
    assert.deepEqual(counts(), [[4, 0, 4], [0, 0, 0]]);
    repository.completePracticeSession(workbook.id, [
      { entryId: missed.id, answers: [false, false, false, true] }, { entryId: known.id, answers: [true] }, { entryId: soon.id, answers: [true], reviewSoon: true },
    ], "2026-10-05");
    assert.deepEqual(counts(), [[4, 0, 1], [0, 0, 0]]);
    const dueOn = (day: number) => { t.mock.timers.setTime(new Date(2026, 9, day, 12).getTime()); return counts()[0][1]; };
    assert.deepEqual([5, 6, 7, 19, 20].map(dueOn), [0, 1, 2, 2, 3]); // 1 day after three mistakes, 2 when marked, 15 without mistakes.
    db.prepare("UPDATE entry_stats SET next_test_deadline = ? WHERE entry_id = ?").run(new Date(2026, 9, 25, 0, 30).toISOString(), known.id);
    assert.deepEqual([24, 25].map(dueOn), [2, 3]); // An old timestamp counts by its local day.
  } finally { db.close(); repository.close(); temp.cleanup(); }
});

test("menu lines describe each workbook in words", () => {
  const detail = (wordCount: number, dueCount: number, newCount: number) => {
    const { words, due, rest } = workbookDetail({ wordCount, dueCount, newCount });
    return [words, due, rest].filter(Boolean).join(" · ");
  };
  assert.equal(detail(741, 38, 96), "741 words · 38 to review · 96 new");
  assert.equal(detail(684, 17, 0), "684 words · 17 to review");
  assert.equal(detail(320, 0, 206), "320 words · nothing to review · 206 new");
  assert.equal(detail(1, 0, 1), "1 word · 1 new");
  assert.equal(detail(0, 0, 0), "No words yet");
  assert.equal(reviewSummary([{ dueCount: 38 }, { dueCount: 0 }, { dueCount: 17 }]), "55 words to review today");
  assert.equal(reviewSummary([{ dueCount: 1 }]), "1 word to review today");
  assert.equal(reviewSummary([{ dueCount: 0 }]), "Nothing to review today");
});

test("the menu gives up blank rows before it scrolls, and details only in short terminals", () => {
  assert.deepEqual(workbookMenuLayout(40, 4), { topRows: 4, compact: false, spacious: true, viewport: 15 });
  assert.deepEqual(workbookMenuLayout(24, 5), { topRows: 0, compact: false, spacious: true, viewport: 7 });
  assert.deepEqual(workbookMenuLayout(24, 6), { topRows: 0, compact: false, spacious: false, viewport: 7 });
  assert.deepEqual(workbookMenuLayout(14, 4), { topRows: 0, compact: true, spacious: false, viewport: 8 });
  assert.equal(workbookMenuLayout(4, 4).viewport, 1);
});

test("progress bars fill only as far as the goal is met", () => {
  const ratios: Array<[number, number, string]> = [
    [0, 1, "──────────"], [1, 3, "━━━───────"], [2, 3, "━━━━━━────"], [9, 10, "━━━━━━━━━─"], [1, 1, "━━━━━━━━━━"], [12, 10, "━━━━━━━━━━"], [999, 1000, "━━━━━━━━━─"],
  ];
  for (const [todayPracticeCount, dailyGoal, bar] of ratios) assert.equal(buildWorkbookProgress({ todayPracticeCount, dailyGoal }).bar, bar);
});
