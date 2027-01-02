import { createPresetAttributes } from "../../src/domain/attributes.js";
import assert from "node:assert/strict";
import { mkdtempSync, renameSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { defaultDbPath, TagDataLossError, ValidationError, VocabularyRepository, WorkbookDataLossError, WorkbookConfigurationInput } from "../../src/data/db.js";
import { assertDatabaseIntegrity, CURRENT_SCHEMA_VERSION, runSchemaMigrations, SCHEMA_MIGRATIONS } from "../../src/data/schema.js";
import type { EntryRow, ImportEntryInput } from "../../src/data/db.js";
import { planImport } from "../../src/domain/import-plan.js";
import { VocabularyBackend } from "../../src/data/backend.js";

function temporaryDatabase(): { directory: string; path: string; cleanup: () => void } {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-"));
  return { directory, path: join(directory, "vocab.db"), cleanup: () => rmSync(directory, { recursive: true, force: true }) };
}

function basicWorkbook(name = "Test"): WorkbookConfigurationInput {
  return {
    name, vocabularyKind: "preset_language", vocabularyLabel: "Japanese", vocabularyLanguageCode: "JP",
    meaningAttributes: [{ position: 1, label: "English", languageCode: "EN" }],
    presetAttributes: createPresetAttributes("JP"), optionalAttributes: [],
    tagTypes: [{ name: "Part of Speech", visible: false, tags: [{ name: "名詞" }] }],
  };
}

function customAttributesWorkbook(): WorkbookConfigurationInput {
  return { ...basicWorkbook(), vocabularyKind: "non_language", vocabularyLanguageCode: null, presetAttributes: [],
    optionalAttributes: [
      { key: "kana", label: "Kana", languageCode: null, required: false, visible: false, displayOrder: 1 },
      { key: "example_sentence_1", label: "Example Sentence 1", languageCode: null, required: false, visible: false, displayOrder: 2 },
    ],
  };
}

test("optional meanings support blank entry values and preserve visibility across settings and restart", () => {
  const temp = temporaryDatabase();
  let repository = new VocabularyRepository(temp.path);
  try {
    const workbook = repository.createWorkbook("Optional meanings");
    assert.equal(workbook.meaningAttributes[0].visible, true);
    for (const value of ["", "   "]) {
      const entry = repository.addEntry(workbook.id, `word${value.length}`, value);
      assert.deepEqual(entry.meanings, [""]);
      assert.equal(repository.updateEntry(entry.id, entry.vocabulary, "  ").meaning, "");
    }
    assert.throws(() => repository.addEntry(workbook.id, "  ", ""), /required/);
    const fields = workbook.metadataAttributes.filter((field) => field.role !== "vocabulary").map((field) => ({ ...field, visible: false }));
    const hidden = repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields });
    assert.equal(hidden.meaningAttributes[0].visible, false);
    assert.equal(hidden.metadataAttributes.find((field) => field.role === "meaning")?.required, false);
    const { visible: _visible, ...meaning } = hidden.meaningAttributes[0];
    repository.updateWorkbookSettings(workbook.id, "Renamed", workbook.vocabularyLabel, null, [meaning]);
    repository.close();
    repository = new VocabularyRepository(temp.path);
    const reopened = repository.getWorkbook(workbook.id)!;
    assert.equal(reopened.meaningAttributes[0].visible, false);
    const shown = repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields: fields.map((field) => ({ ...field, visible: true })) });
    assert.equal(shown.meaningAttributes[0].visible, true);
  } finally { repository.close(); temp.cleanup(); }
});

test("migration 11 clears required meaning flags while preserving values and visibility", () => {
  const temp = temporaryDatabase();
  try {
    const repository = new VocabularyRepository(temp.path);
    const workbook = repository.createWorkbook("Upgrade", "Word", null, [
      { position: 1, label: "Meaning", languageCode: null, visible: false },
      { position: 2, label: "Other", languageCode: null, visible: true },
    ]);
    const entry = repository.addEntry(workbook.id, "word", "definition", ["definition", "other"]);
    repository.close();
    const db = new DatabaseSync(temp.path);
    db.exec("DELETE FROM schema_migrations WHERE version = 11; UPDATE workbook_fields SET is_required = 1 WHERE role = 'meaning'");
    runSchemaMigrations(db);
    assert.deepEqual(db.prepare("SELECT is_required, is_visible FROM workbook_fields ORDER BY position").all().map((row) => [row.is_required, row.is_visible]), [[0, 0], [0, 1]]);
    assertDatabaseIntegrity(db);
    db.close();
    const upgraded = new VocabularyRepository(temp.path);
    try { assert.deepEqual(upgraded.getEntry(entry.id)?.meanings, ["definition", "other"]); }
    finally { upgraded.close(); }
  } finally { temp.cleanup(); }
});

test("fresh databases use the current schema and migrations are idempotent", () => {
  const temp = temporaryDatabase();
  try {
    const repository = new VocabularyRepository(temp.path); repository.close();
    const db = new DatabaseSync(temp.path);
    assert.equal(SCHEMA_MIGRATIONS.at(-1)?.version, CURRENT_SCHEMA_VERSION);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM schema_migrations").get() as { count: number }).count, CURRENT_SCHEMA_VERSION);
    assert.equal((db.prepare("SELECT dflt_value FROM pragma_table_info('tag_types') WHERE name='is_visible'").get() as { dflt_value: string }).dflt_value, "0");
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM sqlite_master WHERE type='table' AND name IN ('pos_tags','entry_pos_tags')").get() as { count: number }).count, 0);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM pragma_table_info('workbooks') WHERE name='import_file_path'").get() as { count: number }).count, 1);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM sqlite_master WHERE type='table' AND name LIKE 'mvp_%'").get() as { count: number }).count, 0);
    assertDatabaseIntegrity(db); db.close();
    const reopened = new VocabularyRepository(temp.path); reopened.close();
  } finally { temp.cleanup(); }
});

test("homepage progress defaults on after upgrade and persists independently of tier colors", () => {
  const temp = temporaryDatabase();
  try {
    const db = new DatabaseSync(temp.path);
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 8));
    db.prepare("UPDATE app_settings SET tier_colors_enabled = 0 WHERE singleton_id = 1").run();
    db.close();
    const backend = new VocabularyBackend(temp.path);
    try {
      assert.equal(backend.getWorkbookProgressEnabled(), true);
      assert.equal(backend.setWorkbookProgressEnabled(false), false);
      assert.equal(backend.getWorkbookProgressEnabled(), false);
      assert.equal(backend.getTierColorsEnabled(), false);
    } finally { backend.close(); }
    const reopened = new VocabularyBackend(temp.path);
    try {
      assert.equal(reopened.getWorkbookProgressEnabled(), false);
      assert.equal(reopened.setWorkbookProgressEnabled(true), true);
      assert.equal(reopened.getWorkbookProgressEnabled(), true);
      assert.equal(reopened.getTierColorsEnabled(), false);
    } finally { reopened.close(); }
  } finally { temp.cleanup(); }
});

test("the profile's review chart is on after an upgrade, and stays off once hidden", () => {
  const temp = temporaryDatabase();
  try {
    const db = new DatabaseSync(temp.path);
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 23));
    db.close();
    for (const shown of [true, false]) {
      const backend = new VocabularyBackend(temp.path);
      try {
        assert.equal(backend.getProfileChartEnabled(), shown);
        assert.equal(backend.setProfileChartEnabled(false), false);
      } finally { backend.close(); }
    }
  } finally { temp.cleanup(); }
});

test("TTS defaults to Windows SAPI and saves the enabled flag and engine together", () => {
  const temp = temporaryDatabase();
  try {
    const backend = new VocabularyBackend(temp.path);
    try {
      const workbook = backend.createConfiguredWorkbook(basicWorkbook());
      assert.deepEqual(backend.getTtsSettings(), { enabled: true, providerId: "windows-sapi-ja" });
      assert.throws(() => backend.updateWorkbookSettingsSections(workbook.id, { tts: { enabled: true, providerId: "   " } }), /required/);
      assert.throws(() => backend.updateWorkbookSettingsSections(workbook.id, { tts: { enabled: false, providerId: "null" } }), /must identify an engine/);
      backend.updateWorkbookSettingsSections(workbook.id, { tts: { enabled: false, providerId: "voicevox-ja" } });
    } finally { backend.close(); }
    const reopened = new VocabularyBackend(temp.path);
    try { assert.deepEqual(reopened.getTtsSettings(), { enabled: false, providerId: "voicevox-ja" }); }
    finally { reopened.close(); }
  } finally { temp.cleanup(); }
});

test("migration 13 preserves a saved engine and carries forward legacy Disabled", () => {
  const cases = [
    { legacyId: "azure-speech-ja", enabled: true, providerId: "azure-speech-ja" },
    { legacyId: "null", enabled: false, providerId: "windows-sapi-ja" },
  ];
  for (const { legacyId, enabled, providerId } of cases) {
    const temp = temporaryDatabase();
    try {
      const db = new DatabaseSync(temp.path);
      try {
        runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 12));
        db.prepare("UPDATE app_settings SET tts_provider_id = ? WHERE singleton_id = 1").run(legacyId);
      } finally { db.close(); }
      const repository = new VocabularyRepository(temp.path);
      try { assert.deepEqual(repository.getTtsSettings(), { enabled, providerId }); }
      finally { repository.close(); }
    } finally { temp.cleanup(); }
  }
});

test("the default database path is stable and the environment override wins", () => {
  const temp = temporaryDatabase();
  const originalCwd = process.cwd();
  const originalOverride = process.env.VOCAB_HELPER_DB_PATH;
  try {
    delete process.env.VOCAB_HELPER_DB_PATH;
    process.chdir(temp.directory);
    assert.equal(defaultDbPath(), resolve(dirname(fileURLToPath(import.meta.url)), "..", "..", "vocab.db"));
    process.env.VOCAB_HELPER_DB_PATH = temp.path;
    assert.equal(defaultDbPath(), temp.path);
  } finally {
    process.chdir(originalCwd);
    if (originalOverride === undefined) delete process.env.VOCAB_HELPER_DB_PATH;
    else process.env.VOCAB_HELPER_DB_PATH = originalOverride;
    temp.cleanup();
  }
});

test("legacy databases are rejected without modification and release their file handle", () => {
  const temp = temporaryDatabase();
  const movedPath = join(temp.directory, "legacy.db");
  try {
    const db = new DatabaseSync(temp.path);
    db.exec("CREATE TABLE mvp_workbooks (id INTEGER PRIMARY KEY)");
    db.close();

    assert.throws(() => new VocabularyRepository(temp.path), /unsupported legacy VocabHelper schema/i);
    renameSync(temp.path, movedPath);

    const unchanged = new DatabaseSync(movedPath, { readOnly: true });
    assert.equal((unchanged.prepare("SELECT COUNT(*) AS count FROM sqlite_master WHERE type='table' AND name='mvp_workbooks'").get() as { count: number }).count, 1);
    assert.equal((unchanged.prepare("SELECT COUNT(*) AS count FROM sqlite_master WHERE type='table' AND name IN ('schema_migrations','workbooks')").get() as { count: number }).count, 0);
    unchanged.close();
  } finally { temp.cleanup(); }
});

test("databases from newer application versions are rejected without migration", () => {
  const temp = temporaryDatabase();
  try {
    const repository = new VocabularyRepository(temp.path);
    repository.close();
    const db = new DatabaseSync(temp.path);
    const futureVersion = CURRENT_SCHEMA_VERSION + 1;
    db.prepare("INSERT INTO schema_migrations (version, applied_at) VALUES (?, ?)").run(futureVersion, new Date().toISOString());
    db.close();

    assert.throws(() => new VocabularyRepository(temp.path), new RegExp(`newer schema version ${futureVersion}`, "i"));
    const unchanged = new DatabaseSync(temp.path, { readOnly: true });
    assert.equal((unchanged.prepare("SELECT MAX(version) AS version FROM schema_migrations").get() as { version: number }).version, futureVersion);
    unchanged.close();
  } finally { temp.cleanup(); }
});

test("a failed migration rolls back its schema and ledger row", () => {
  const temp = temporaryDatabase();
  try {
    const db = new DatabaseSync(temp.path); runSchemaMigrations(db);
    const failedVersion = CURRENT_SCHEMA_VERSION + 1;
    assert.throws(() => runSchemaMigrations(db, [{ version: failedVersion, apply(inner) { inner.exec("CREATE TABLE rollback_probe (id INTEGER); INSERT INTO missing_table VALUES (1)"); } }]), new RegExp(`migration ${failedVersion} failed`, "i"));
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM sqlite_master WHERE name='rollback_probe'").get() as { count: number }).count, 0);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM schema_migrations WHERE version=?").get(failedVersion) as { count: number }).count, 0);
    db.close();
  } finally { temp.cleanup(); }
});

test("entry stats, priority, ownership, and cascades are enforced", () => {
  const temp = temporaryDatabase();
  try {
    const repository = new VocabularyRepository(temp.path);
    const first = repository.createConfiguredWorkbook(basicWorkbook("First"));
    const second = repository.createConfiguredWorkbook(basicWorkbook("Second"));
    const firstTag = repository.listTagTypes(first.id)[0].tags[0]; const secondTag = repository.listTagTypes(second.id)[0].tags[0];
    assert.throws(() => repository.addEntry(first.id, "猫", "cat", ["cat"], {}, [secondTag.id]), /does not belong/);
    const entry = repository.addEntry(first.id, "猫", "cat", ["cat"], { kana: "ねこ" }, [firstTag.id]);
    assert.equal(entry.tier, "gray"); assert.equal(entry.testCount, 0); assert.equal(entry.errorCount, 0);
    assert.equal(repository.completePracticeSession(first.id, [{ entryId: entry.id, answers: [false, true] }], "2026-10-25")[0].errorCount, 1);
    assert.equal(repository.completePracticeSession(first.id, [{ entryId: entry.id, answers: [true] }], "2026-10-25")[0].errorCount, 0);
    repository.deleteEntry(entry.id); repository.close();
    const db = new DatabaseSync(temp.path);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM entry_stats").get() as { count: number }).count, 0);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM entry_field_values").get() as { count: number }).count, 0);
    assertDatabaseIntegrity(db); db.close();
  } finally { temp.cleanup(); }
});

test("v3 workbooks migrate to v4 with an empty import file path", () => {
  const temp = temporaryDatabase();
  try {
    const db = new DatabaseSync(temp.path);
    runSchemaMigrations(db, SCHEMA_MIGRATIONS.filter((migration) => migration.version <= 3));
    db.prepare(`INSERT INTO workbooks
      (name,vocabulary_kind,vocabulary_label,vocabulary_language_code,preset_enabled,created_at,updated_at)
      VALUES ('Existing','preset_language','Japanese','JP',1,'2026-01-01','2026-01-01')`).run();
    runSchemaMigrations(db);
    assert.equal((db.prepare("SELECT import_file_path FROM workbooks WHERE name='Existing'").get() as { import_file_path: string | null }).import_file_path, null);
    db.close();
  } finally { temp.cleanup(); }
});

test("import file paths are persisted per workbook and can be cleared", () => {
  const temp = temporaryDatabase();
  try {
    let repository = new VocabularyRepository(temp.path);
    const first = repository.createConfiguredWorkbook(basicWorkbook("First"));
    const second = repository.createConfiguredWorkbook(basicWorkbook("Second"));
    assert.equal(first.importFilePath, null);
    const savedPath = resolve("imports", "first.txt");
    assert.equal(repository.setWorkbookImportFilePath(first.id, ` ${join("imports", "first.txt")} `).importFilePath, savedPath);
    assert.equal(repository.getWorkbook(second.id)?.importFilePath, null);
    repository.close();
    repository = new VocabularyRepository(temp.path);
    assert.equal(repository.getWorkbook(first.id)?.importFilePath, savedPath);
    assert.equal(repository.setWorkbookImportFilePath(first.id, "").importFilePath, null);
    repository.close();
    repository = new VocabularyRepository(temp.path);
    assert.equal(repository.getWorkbook(first.id)?.importFilePath, null);
    repository.close();
  } finally { temp.cleanup(); }
});

test("bulk imports write complete entries atomically and synchronize duplicates", () => {
  const temp = temporaryDatabase();
  try {
    const repository = new VocabularyRepository(temp.path);
    const workbook = repository.createConfiguredWorkbook(basicWorkbook());
    const noun = repository.listTagTypes(workbook.id)[0].tags[0];
    assert.throws(() => repository.importEntries(workbook.id, [
      { vocabulary: "猫", meanings: ["cat"], attributes: { kana: "ねこ" }, tagIds: [noun.id] },
      { vocabulary: "犬", meanings: ["dog"], attributes: {}, tagIds: [999999] },
    ]), /does not belong/);
    assert.equal(repository.countEntries(workbook.id), 0);

    const imported = repository.importEntries(workbook.id, [
      { vocabulary: "猫", meanings: ["cat"], attributes: { kana: "ねこ" }, tagIds: [noun.id] },
      { vocabulary: "犬", meanings: ["dog"], attributes: {}, tagIds: [] },
    ]);
    assert.equal(imported.added, 2);
    assert.equal(imported.entries[0].attributes.kana, "ねこ");
    assert.deepEqual(imported.entries[0].tags.map((tag) => tag.id), [noun.id]);
    const synchronized = repository.importEntries(workbook.id, [
      { vocabulary: "猫", meanings: ["feline"], attributes: {}, tagIds: [] },
    ]);
    assert.equal(synchronized.updated, 1);
    assert.equal(repository.getEntry(imported.entries[0].id)?.meaning, "feline");
    assert.equal(repository.countEntries(workbook.id), 2);
    repository.close();
  } finally { temp.cleanup(); }
});

function seedTestRecord(repository: VocabularyRepository, entryId: number): EntryRow {
  const workbookId = repository.getEntry(entryId)!.workbookId;
  const [tested] = repository.completePracticeSession(workbookId, [{ entryId, answers: [false, true] }], "2026-10-25");
  assert.equal(tested.testCount, 2);
  assert.equal(tested.errorCount, 1);
  assert.ok(tested.lastTested);
  assert.ok(tested.nextTestDeadline);
  return tested;
}

function saveEntryThrough(repository: VocabularyRepository, mode: "edit" | "import", current: EntryRow, input: ImportEntryInput, preserveTestData = false): EntryRow {
  if (mode === "edit") return repository.updateEntry(current.id, input.vocabulary, input.meanings[0], input.meanings, input.attributes, input.tagIds, preserveTestData ? { preserveTestData: true } : undefined);
  assert.deepEqual(planImport(repository.getWorkbook(current.workbookId)!, repository.listEntries(current.workbookId), [input]).map((item) => item.status), ["changed"]);
  const result = repository.importEntries(current.workbookId, [input], { preserveTestData });
  assert.equal(result.added, 0);
  assert.equal(result.updated, 1);
  assert.equal(result.unchanged, 0);
  return result.entries[0];
}

for (const mode of ["edit", "import"] as const) {
  const changes = ["primary meaning", "secondary meaning", "optional field", "cleared optional field", "tags", ...(mode === "edit" ? ["vocabulary"] : [])];
  for (const change of changes) {
    for (const preserveTestData of [false, true]) {
      test(`${mode} ${preserveTestData ? "preserves" : "resets"} the complete test record when ${change} changes`, () => {
        const temp = temporaryDatabase();
        let repository = new VocabularyRepository(temp.path);
        try {
          const config = basicWorkbook();
          config.meaningAttributes.push({ position: 2, label: "Secondary", languageCode: "EN" });
          const workbook = repository.createConfiguredWorkbook(config);
          const tag = repository.listTagTypes(workbook.id)[0].tags[0];
          const current = repository.addEntry(workbook.id, "word", "meaning", ["meaning", "secondary"], { kana: "reading" }, [tag.id]);
          const unrelated = seedTestRecord(repository, repository.addEntry(workbook.id, "other", "other meaning").id);
          seedTestRecord(repository, current.id);
          const statsBefore = repository.getEntryStats(current.id);
          const historyBefore = repository.listDailyPractice(workbook.id);
          const input: ImportEntryInput = { vocabulary: current.vocabulary, meanings: [...current.meanings], attributes: { ...current.attributes }, tagIds: [tag.id] };
          if (change === "vocabulary") input.vocabulary = "renamed";
          else if (change === "primary meaning") input.meanings[0] = "updated meaning";
          else if (change === "secondary meaning") input.meanings[1] = "updated secondary";
          else if (change === "optional field") input.attributes.kana = "updated reading";
          else if (change === "cleared optional field") delete input.attributes.kana;
          else input.tagIds = [];

          const saved = saveEntryThrough(repository, mode, current, input, preserveTestData);
          assert.equal(saved.id, current.id);
          assert.equal(saved.createdAt, current.createdAt);
          assert.equal(saved.vocabulary, input.vocabulary);
          assert.deepEqual(saved.meanings, input.meanings);
          assert.equal(saved.attributes.kana, input.attributes.kana ?? "");
          assert.deepEqual(saved.tags.map((item) => item.id), input.tagIds);
          assert.deepEqual(repository.getEntryStats(saved.id), preserveTestData ? statsBefore : {
            testCount: 0, errorCount: 0, lastTested: null, nextTestDeadline: null, tier: "gray",
          });
          assert.deepEqual(repository.listDailyPractice(workbook.id), historyBefore);
          repository.close();
          repository = new VocabularyRepository(temp.path);
          assert.deepEqual(repository.getEntry(saved.id), saved);
          assert.deepEqual(repository.getEntry(unrelated.id), unrelated);
          if (!preserveTestData) assert.equal(repository.listPracticeOrder(workbook.id)[0].id, saved.id);
        } finally { repository.close(); temp.cleanup(); }
      });
    }
  }

  test(`${mode} preserves test records and timestamps for equivalent content`, () => {
    const temp = temporaryDatabase();
    const repository = new VocabularyRepository(temp.path);
    try {
      const config = basicWorkbook();
      config.tagTypes[0].tags.push({ name: "second tag" });
      const workbook = repository.createConfiguredWorkbook(config);
      const tagIds = repository.listTagTypes(workbook.id)[0].tags.map((tag) => tag.id);
      const current = seedTestRecord(repository, repository.addEntry(workbook.id, "word", "meaning", ["meaning"], {}, tagIds).id);
      const input: ImportEntryInput = { vocabulary: " word ", meanings: [" meaning "], attributes: {}, tagIds: [tagIds[1], tagIds[0], tagIds[1]] };
      if (mode === "edit") {
        for (const preserveTestData of [false, true]) {
          assert.deepEqual(repository.updateEntry(current.id, input.vocabulary, input.meanings[0], input.meanings, input.attributes, input.tagIds, { preserveTestData }), current);
        }
      } else {
        assert.deepEqual(planImport(repository.getWorkbook(workbook.id)!, repository.listEntries(workbook.id), [input]).map((item) => item.status), ["unchanged"]);
        const result = repository.importEntries(workbook.id, [input]);
        assert.equal(result.updated, 0);
        assert.equal(result.unchanged, 1);
        assert.deepEqual(result.entries, [current]);
      }
      assert.deepEqual(repository.getEntry(current.id), current);
    } finally { repository.close(); temp.cleanup(); }
  });

  test(`${mode} rolls back content and test resets when a write fails`, () => {
    const temp = temporaryDatabase();
    const repository = new VocabularyRepository(temp.path);
    try {
      const workbook = repository.createConfiguredWorkbook(basicWorkbook());
      const first = seedTestRecord(repository, repository.addEntry(workbook.id, "first", "first meaning").id);
      const failing = seedTestRecord(repository, repository.addEntry(workbook.id, "failing", "old meaning").id);
      const db = new DatabaseSync(temp.path);
      try {
        db.exec(`CREATE TRIGGER fail_test_reset BEFORE UPDATE ON entry_stats
          WHEN OLD.entry_id = ${failing.id} AND NEW.test_count = 0
          BEGIN SELECT RAISE(ABORT, 'test reset failed'); END`);
      } finally { db.close(); }
      const input = { vocabulary: failing.vocabulary, meanings: ["new meaning"], attributes: { kana: "new reading" }, tagIds: [] };
      if (mode === "edit") {
        assert.throws(() => repository.updateEntry(failing.id, input.vocabulary, input.meanings[0], input.meanings, input.attributes, input.tagIds), /test reset failed/);
      } else {
        assert.throws(() => repository.importEntries(workbook.id, [
          { ...input, vocabulary: first.vocabulary },
          { ...input, vocabulary: "new entry" },
          input,
        ]), /test reset failed/);
      }
      assert.deepEqual(repository.getEntry(first.id), first);
      assert.deepEqual(repository.getEntry(failing.id), failing);
      assert.equal(repository.countEntries(workbook.id), 2);
    } finally { repository.close(); temp.cleanup(); }
  });
}

test("preserving test data rolls back content and assignments when saving fails", () => {
  const temp = temporaryDatabase();
  const repository = new VocabularyRepository(temp.path);
  try {
    const workbook = repository.createConfiguredWorkbook(basicWorkbook());
    const tag = repository.listTagTypes(workbook.id)[0].tags[0];
    const current = seedTestRecord(repository, repository.addEntry(workbook.id, "word", "meaning", ["meaning"], { kana: "reading" }, [tag.id]).id);
    const historyBefore = repository.listDailyPractice(workbook.id);
    const db = new DatabaseSync(temp.path);
    try {
      db.exec(`CREATE TRIGGER fail_assignment_save BEFORE DELETE ON entry_tags
        WHEN OLD.entry_id = ${current.id}
        BEGIN SELECT RAISE(ABORT, 'assignment write failed'); END`);
    } finally { db.close(); }
    assert.throws(() => repository.updateEntry(current.id, "changed", "changed meaning", ["changed meaning"], { kana: "changed reading" }, [tag.id], { preserveTestData: true }), /assignment write failed/);
    assert.throws(() => repository.importEntries(workbook.id, [
      { vocabulary: "new", meanings: ["new meaning"], attributes: {}, tagIds: [] },
      { vocabulary: "word", meanings: ["changed meaning"], attributes: { kana: "changed reading" }, tagIds: [] },
    ], { preserveTestData: true }), /assignment write failed/);
    assert.equal(repository.countEntries(workbook.id), 1);
    assert.deepEqual(repository.getEntry(current.id), current);
    assert.deepEqual(repository.listDailyPractice(workbook.id), historyBefore);
  } finally { repository.close(); temp.cleanup(); }
});

test("workbook updates require confirmation before deleting populated fields", () => {
  const temp = temporaryDatabase();
  try {
    const repository = new VocabularyRepository(temp.path); const input = customAttributesWorkbook(); const workbook = repository.createConfiguredWorkbook(input);
    repository.addEntry(workbook.id, "猫", "cat", ["cat"], { kana: "ねこ", example_sentence_1: "A cat." });
    const changed = { ...input, optionalAttributes: input.optionalAttributes.filter((field) => field.key !== "example_sentence_1") };
    const impact = repository.previewWorkbookUpdate(workbook.id, changed);
    assert.deepEqual(impact.populatedFields.map((field) => field.label), ["Example Sentence 1"]);
    assert.throws(() => repository.updateConfiguredWorkbook(workbook.id, changed), (error) => error instanceof WorkbookDataLossError);
    repository.updateConfiguredWorkbook(workbook.id, changed, true);
    assert.equal(repository.getEntry(1)?.attributes.example_sentence_1, undefined);
    repository.close();
  } finally { temp.cleanup(); }
});

test("attribute updates preserve stable meaning identity and values when a middle meaning is removed", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const input = basicWorkbook();
    input.meaningAttributes = [
      { position: 1, label: "English", languageCode: "EN" },
      { position: 2, label: "Definition", languageCode: "EN" },
      { position: 3, label: "Alias", languageCode: "EN" },
    ];
    const workbook = repository.createConfiguredWorkbook(input);
    const entry = repository.addEntry(workbook.id, "cat", "cat", ["cat", "small feline", "kitty"]);
    const before = repository.getWorkbook(workbook.id)!;
    const alias = before.metadataAttributes.find((field) => field.role === "meaning" && field.label === "Alias")!;
    const fields = before.metadataAttributes.filter((field) => field.key !== "vocab" && field.label !== "Definition");

    assert.deepEqual(repository.previewWorkbookAttributesUpdate(workbook.id, { vocabularyLabel: before.vocabularyLabel, fields }).populatedFields.map((field) => field.label), ["Definition"]);
    const updated = repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: before.vocabularyLabel, fields }, true);
    const movedAlias = updated.metadataAttributes.find((field) => field.label === "Alias")!;
    assert.equal(movedAlias.id, alias.id);
    assert.equal(movedAlias.displayOrder, 2);
    assert.deepEqual(repository.getEntry(entry.id)?.meanings, ["cat", "kitty"]);
  } finally { repository?.close(); temp.cleanup(); }
});

test("new attributes receive blank values and the primary meaning can be optional and hidden", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const workbook = repository.createConfiguredWorkbook(basicWorkbook());
    const entry = repository.addEntry(workbook.id, "cat", "cat");
    const fields = workbook.metadataAttributes.filter((field) => field.key !== "vocab").map((field) => field.role === "meaning" ? { ...field, required: false, visible: false } : field);
    fields.push({ key: "meaning_note", role: "meaning", label: "Meaning Note", languageCode: null, required: false, visible: false, displayOrder: 2 });
    fields.push({ key: "source", role: "optional", label: "Source", languageCode: null, required: false, visible: true, displayOrder: 99 });

    const updated = repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: "Term", fields });
    assert.equal(updated.vocabularyLabel, "Term");
    assert.equal(updated.meaningAttributes[0].position, 1);
    const firstMeaning = updated.metadataAttributes.find((field) => field.role === "meaning" && field.displayOrder === 1)!;
    assert.equal(firstMeaning.required, false);
    assert.equal(firstMeaning.visible, false);
    assert.deepEqual(repository.getEntry(entry.id)?.meanings, ["cat", ""]);
    assert.equal(repository.getEntry(entry.id)?.attributes.source, "");
  } finally { repository?.close(); temp.cleanup(); }
});

test("a fully populated meaning can become primary without changing field identity or values", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const input = basicWorkbook();
    input.meaningAttributes = [
      { position: 1, label: "English", languageCode: "EN" },
      { position: 2, label: "Japanese", languageCode: "JP" },
      { position: 3, label: "Chinese", languageCode: "ZH" },
    ];
    const workbook = repository.createConfiguredWorkbook(input);
    const entry = repository.addEntry(workbook.id, "cat", "cat", ["cat", "猫", "猫"]);
    const before = repository.getWorkbook(workbook.id)!;
    const meaningFields = before.metadataAttributes.filter((field) => field.role === "meaning");
    const japanese = meaningFields[1];
    assert.deepEqual(repository.getMeaningPromotionImpact(workbook.id, japanese.id!).emptyEntryCount, 0);

    const fields = [japanese, meaningFields[0], meaningFields[2], ...before.metadataAttributes.filter((field) => field.role === "optional")];
    const updated = repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: before.vocabularyLabel, fields });
    assert.deepEqual(updated.meaningAttributes.map((field) => [field.id, field.label]), [[japanese.id, "Japanese"], [meaningFields[0].id, "English"], [meaningFields[2].id, "Chinese"]]);
    const updatedFields = updated.metadataAttributes.filter((field) => field.role === "meaning");
    assert.equal(updatedFields[0].required, false);
    assert.equal(updatedFields[0].visible, false);
    assert.equal(updatedFields[1].required, false);
    assert.equal(updatedFields[1].visible, true);
    assert.deepEqual(repository.getEntry(entry.id)?.meanings, ["猫", "cat", "猫"]);
    assert.equal(repository.getEntry(entry.id)?.meaning, "猫");
  } finally { repository?.close(); temp.cleanup(); }
});

test("an incomplete meaning can become primary without changing values or visibility", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const input = basicWorkbook();
    input.meaningAttributes = [
      { position: 1, label: "English", languageCode: "EN" },
      { position: 2, label: "Japanese", languageCode: "JP" },
    ];
    const workbook = repository.createConfiguredWorkbook(input);
    repository.addEntry(workbook.id, "cat", "cat", ["cat", "猫"]);
    repository.addEntry(workbook.id, "dog", "dog", ["dog", "  "]);
    const before = repository.getWorkbook(workbook.id)!;
    const meaningFields = before.metadataAttributes.filter((field) => field.role === "meaning");
    assert.equal(repository.getMeaningPromotionImpact(workbook.id, meaningFields[1].id!).emptyEntryCount, 1);

    const fields = [meaningFields[1], meaningFields[0], ...before.metadataAttributes.filter((field) => field.role === "optional")];
    repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: before.vocabularyLabel, fields });
    assert.deepEqual(repository.getWorkbook(workbook.id)?.meaningAttributes.map((field) => field.id), [meaningFields[1].id, meaningFields[0].id]);
    assert.deepEqual(repository.listEntries(workbook.id).map((entry) => entry.meanings), [["猫", "cat"], ["", "dog"]]);
  } finally { repository?.close(); temp.cleanup(); }
});

test("empty workbooks allow primary promotion and blank meanings for later entries", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const input = basicWorkbook();
    input.meaningAttributes = [
      { position: 1, label: "English", languageCode: "EN" },
      { position: 2, label: "Japanese", languageCode: "JP" },
    ];
    const workbook = repository.createConfiguredWorkbook(input);
    const meaningFields = workbook.metadataAttributes.filter((field) => field.role === "meaning");
    assert.equal(repository.getMeaningPromotionImpact(workbook.id, meaningFields[1].id!).emptyEntryCount, 0);
    const fields = [meaningFields[1], meaningFields[0], ...workbook.metadataAttributes.filter((field) => field.role === "optional")];
    repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields });
    assert.deepEqual(repository.addEntry(workbook.id, "cat", "", ["", "cat"]).meanings, ["", "cat"]);
  } finally { repository?.close(); temp.cleanup(); }
});

test("attribute drafts reject invalid identities, section changes, and duplicate labels", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const workbook = repository.createConfiguredWorkbook(basicWorkbook());
    const fields = workbook.metadataAttributes.filter((field) => field.key !== "vocab");
    const meaning = fields.find((field) => field.role === "meaning")!;
    const optional = fields.find((field) => field.role === "optional")!;
    assert.throws(() => repository!.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields: [{ ...meaning, role: "optional" }, ...fields.filter((field) => field !== meaning)] }), ValidationError);
    const newPrimary = { key: "meaning_new", role: "meaning" as const, label: "New Primary", languageCode: null, required: true, visible: true, displayOrder: 1 };
    assert.throws(() => repository!.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields: [newPrimary, ...fields] }), /save a new meaning/i);
    assert.throws(() => repository!.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields: fields.map((field) => field === optional ? { ...field, id: undefined } : field) }), /already belongs/i);
    assert.throws(() => repository!.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields: fields.map((field) => field === optional ? { ...field, label: fields.find((candidate) => candidate.role === "optional" && candidate !== optional)!.label } : field) }), /must be unique/i);

    const changedType = { ...basicWorkbook(), vocabularyKind: "non_language" as const, vocabularyLanguageCode: null, presetAttributes: [] };
    assert.throws(() => repository!.updateConfiguredWorkbook(workbook.id, changedType), /type cannot be changed/i);
    assert.throws(() => repository!.updateConfiguredWorkbook(workbook.id, { ...basicWorkbook(), presetAttributes: [] }), /preset attributes cannot be added or removed/i);
  } finally { repository?.close(); temp.cleanup(); }
});

test("only populated attribute removal requires destructive confirmation", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const workbook = repository.createConfiguredWorkbook(customAttributesWorkbook());
    repository.addEntry(workbook.id, "cat", "cat", ["cat"], { kana: "", example_sentence_1: "A cat." });
    const baseFields = workbook.metadataAttributes.filter((field) => field.key !== "vocab");
    const withoutEmptyKana = baseFields.filter((field) => field.key !== "kana");
    assert.deepEqual(repository.previewWorkbookAttributesUpdate(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields: withoutEmptyKana }).populatedFields, []);
    repository.updateWorkbookAttributes(workbook.id, { vocabularyLabel: workbook.vocabularyLabel, fields: withoutEmptyKana });

    const refreshed = repository.getWorkbook(workbook.id)!;
    const withoutExample = refreshed.metadataAttributes.filter((field) => field.key !== "vocab" && field.key !== "example_sentence_1");
    const impact = repository.previewWorkbookAttributesUpdate(workbook.id, { vocabularyLabel: refreshed.vocabularyLabel, fields: withoutExample });
    assert.deepEqual(impact.populatedFields.map((field) => [field.label, field.valueCount]), [["Example Sentence 1", 1]]);
    assert.throws(() => repository!.updateWorkbookAttributes(workbook.id, { vocabularyLabel: refreshed.vocabularyLabel, fields: withoutExample }), WorkbookDataLossError);
  } finally { repository?.close(); temp.cleanup(); }
});

test("never-tested entries rank before tested entries", () => {
  const temp = temporaryDatabase();
  try {
    const repository = new VocabularyRepository(temp.path); const workbook = repository.createConfiguredWorkbook(basicWorkbook());
    const tested = repository.addEntry(workbook.id, "犬", "dog"); repository.completePracticeSession(workbook.id, [{ entryId: tested.id, answers: [true] }], "2026-10-25");
    const fresh = repository.addEntry(workbook.id, "猫", "cat");
    assert.equal(repository.listPracticeOrder(workbook.id)[0].id, fresh.id);
    repository.close();
  } finally { temp.cleanup(); }
});

test("v1 POS data migrates to generic tag types without losing disabled data", () => {
  const temp = temporaryDatabase();
  let db: DatabaseSync | undefined;
  try {
    db = new DatabaseSync(temp.path);
    runSchemaMigrations(db, [SCHEMA_MIGRATIONS[0]]);
    const addWorkbook = db.prepare(`INSERT INTO workbooks
      (id,name,vocabulary_kind,vocabulary_label,vocabulary_language_code,preset_enabled,pos_enabled,created_at,updated_at)
      VALUES (?,?,?,?,?,?,?,?,?)`);
    addWorkbook.run(1, "Disabled", "preset_language", "Japanese", "JP", 1, 0, "2026-01-01", "2026-01-01");
    addWorkbook.run(2, "Empty enabled", "other_language", "Vocabulary", null, 0, 1, "2026-01-01", "2026-01-01");
    db.prepare("INSERT INTO workbook_fields (workbook_id,field_key,role,position,label,is_required,is_visible,provenance) VALUES (1,'meaning_1','meaning',1,'English',1,1,'custom')").run();
    db.prepare("INSERT INTO entries (id,workbook_id,vocabulary,created_at,updated_at) VALUES (11,1,'猫','2026-01-01','2026-01-01')").run();
    db.prepare("INSERT INTO entry_field_values (entry_id,field_id,workbook_id,value) SELECT 11,id,1,'cat' FROM workbook_fields WHERE workbook_id=1").run();
    db.prepare("INSERT INTO entry_stats (entry_id) VALUES (11)").run();
    db.prepare("INSERT INTO pos_tags (id,workbook_id,name,is_predefined) VALUES (91,1,'名詞',1)").run();
    db.prepare("INSERT INTO entry_pos_tags (entry_id,tag_id,workbook_id) VALUES (11,91,1)").run();
    runSchemaMigrations(db);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM tag_types").get() as { count: number }).count, 2);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM tag_types WHERE is_visible=0").get() as { count: number }).count, 2);
    assert.deepEqual((db.prepare("SELECT id,name FROM tags").all() as Array<{ id: number; name: string }>).map((row) => [row.id, row.name]), [[91, "名詞"]]);
    assert.deepEqual((db.prepare("SELECT entry_id,tag_id FROM entry_tags").all() as Array<{ entry_id: number; tag_id: number }>).map((row) => [row.entry_id, row.tag_id]), [[11, 91]]);
    assert.equal((db.prepare("SELECT COUNT(*) AS count FROM pragma_table_info('workbooks') WHERE name='pos_enabled'").get() as { count: number }).count, 0);
    assertDatabaseIntegrity(db);
  } finally { db?.close(); temp.cleanup(); }
});

test("generic tag updates preserve identities, support multiple assignments, and protect assigned data", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const workbook = repository.createConfiguredWorkbook(basicWorkbook());
    let types = repository.updateWorkbookTags(workbook.id, { types: [
      { id: repository.listTagTypes(workbook.id)[0].id, name: "Part of Speech", visible: true, tags: [{ name: "noun" }, { name: "verb" }, { name: "unused" }] },
      { name: "Topic", visible: false, tags: [{ name: "Travel" }, { name: "noun" }] },
    ] });
    assert.deepEqual(types.map((type) => type.visible), [true, false]);
    const pos = types[0]; const noun = pos.tags.find((tag) => tag.name === "noun")!; const verb = pos.tags.find((tag) => tag.name === "verb")!;
    const travel = types[1].tags.find((tag) => tag.name === "Travel")!;
    const entry = repository.addEntry(workbook.id, "run", "move quickly", ["move quickly"], {}, [noun.id, verb.id, travel.id]);
    assert.deepEqual(entry.tags.map((tag) => tag.name).sort(), ["Travel", "noun", "verb"]);
    assert.throws(() => repository!.updateWorkbookTags(workbook.id, { types: types.map((type) => type.id === pos.id ? { ...type, tags: [...type.tags, { name: "noun" }] } : type) }), /must be unique/);
    types = repository.updateWorkbookTags(workbook.id, { types: types.map((type) => type.id === pos.id ? { ...type, visible: false, tags: type.tags.map((tag) => ({ ...tag, name: tag.name === "noun" ? "verb" : tag.name === "verb" ? "noun" : tag.name })) } : type) });
    assert.equal(types[0].tags.find((tag) => tag.id === noun.id)?.name, "verb");
    assert.equal(types[0].visible, false);
    const withoutUnused = { types: types.map((type) => ({ ...type, tags: type.tags.filter((tag) => tag.name !== "unused") })) };
    repository.updateWorkbookTags(workbook.id, withoutUnused);
    types = repository.listTagTypes(workbook.id);
    const withoutAssigned = { types: types.map((type) => ({ ...type, tags: type.tags.filter((tag) => tag.id !== noun.id) })) };
    assert.throws(() => repository!.updateWorkbookTags(workbook.id, withoutAssigned), TagDataLossError);
    repository.updateWorkbookTags(workbook.id, withoutAssigned, true);
    assert.equal(repository.getEntry(entry.id)?.tags.some((tag) => tag.id === noun.id), false);
    types = repository.listTagTypes(workbook.id);
    const withoutTopic = { types: types.filter((type) => type.name !== "Topic") };
    assert.throws(() => repository!.updateWorkbookTags(workbook.id, withoutTopic), TagDataLossError);
    repository.updateWorkbookTags(workbook.id, withoutTopic, true);
    assert.equal(repository.listTagTypes(workbook.id).some((type) => type.name === "Topic"), false);
    assert.equal(repository.getEntry(entry.id)?.tags.some((tag) => tag.id === travel.id), false);
  } finally { repository?.close(); temp.cleanup(); }
});

test("tag drafts reject cross-workbook IDs and moving a tag between types", () => {
  const temp = temporaryDatabase(); let repository: VocabularyRepository | undefined;
  try {
    repository = new VocabularyRepository(temp.path);
    const first = repository.createConfiguredWorkbook(basicWorkbook("First"));
    const second = repository.createConfiguredWorkbook(basicWorkbook("Second"));
    const firstType = repository.listTagTypes(first.id)[0]; const secondType = repository.listTagTypes(second.id)[0];
    assert.throws(() => repository!.updateWorkbookTags(first.id, { types: [{ id: secondType.id, name: secondType.name, visible: secondType.visible, tags: [] }] }), /does not belong/);
    assert.throws(() => repository!.updateWorkbookTags(first.id, { types: [{ id: firstType.id, name: firstType.name, visible: firstType.visible, tags: [] }, { name: "Other", visible: false, tags: [{ id: firstType.tags[0].id, name: firstType.tags[0].name }] }] }), /does not belong/);
  } finally { repository?.close(); temp.cleanup(); }
});

test("related entries are found by name or by their verb pair, only among words of the same language", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const [n4, n5, english, plain] = [["N4", "JP"], ["N5", "JP"], ["English", "EN"], ["Plain", null]].map(([name, code]) => repository.createWorkbook(name!, "Word", code));
    const key = (workbook: typeof n4, preset: string) => workbook.metadataAttributes.find((field) => field.presetKey === preset)!.key;
    const entry = repository.addEntry(n4.id, "閉まる", "to close");
    const pair = repository.addEntry(n5.id, "閉める", "to close it", undefined, { [key(n5, "kana")]: "しめる", [key(n5, "verb_pair")]: "{閉まる}", [key(n5, "common_collocations")]: "窓を閉める" });
    const decomposed = repository.addEntry(n5.id, "か\u3099", "ga");
    const own = repository.addEntry(n4.id, "終わる", "to end");
    repository.addEntry(n5.id, "終わる", "to end");
    repository.addEntry(english.id, "終わる", "another language");
    const found = repository.listRelatedEntries(entry.id, ["終わる", "が"]);
    assert.deepEqual(found.map(({ id }) => id).slice(0, 3), [own.id, pair.id, decomposed.id]); // Its own workbook comes first.
    assert.equal(found.length, 4);
    assert.deepEqual(found[1], { id: pair.id, workbookId: n5.id, vocabulary: "閉める", meaning: "to close it", kana: "しめる", collocations: "窓を閉める", verbPair: "{閉まる}" });
    assert.deepEqual(repository.listRelatedEntries(own.id, []), []);
    const saved = repository.listSavedWords(n4.id);
    assert.deepEqual(saved.map(({ entryId, workbookName }) => [entryId, workbookName]).slice(0, 3), [[entry.id, "N4"], [own.id, "N4"], [pair.id, "N5"]]);
    assert.equal(saved.length, 5);
    assert.deepEqual(saved[2], { entryId: pair.id, workbookId: n5.id, workbookName: "N5", vocabulary: "閉める", kana: "しめる", meaning: "to close it" });
    // A workbook without a language only knows its own words.
    const word = repository.addEntry(plain.id, "word", "meaning");
    const other = repository.addEntry(plain.id, "other", "meaning");
    repository.addEntry(repository.createWorkbook("Plain 2").id, "other", "meaning");
    assert.deepEqual(repository.listRelatedEntries(word.id, ["other"]).map(({ id }) => id), [other.id]);
    assert.deepEqual(repository.listSavedWords(plain.id).map(({ entryId }) => entryId), [word.id, other.id]);
  } finally { repository.close(); }
});
