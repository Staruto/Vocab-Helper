import { DatabaseSync } from "node:sqlite";
import { reviewDeadline } from "../domain/calendar.js";
import { LANGUAGE_PRESET_DEFINITIONS, VERB_PAIR_PRESET } from "../domain/language-presets.js";

export const CURRENT_SCHEMA_VERSION = 26;

export type SchemaMigration = {
  version: number;
  apply: (db: DatabaseSync) => void;
};

function tableExists(db: DatabaseSync, name: string): boolean {
  return Boolean(db.prepare("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?").get(name));
}

export function hasUnsupportedLegacySchema(db: DatabaseSync): boolean {
  return tableExists(db, "mvp_workbooks") || tableExists(db, "vocab_entries");
}

export const SCHEMA_MIGRATIONS: SchemaMigration[] = [
  {
    version: 1,
    apply(db) {
      db.exec(`
        CREATE TABLE app_settings (
          singleton_id INTEGER PRIMARY KEY CHECK (singleton_id = 1),
          current_workbook_id INTEGER NULL,
          tier_colors_enabled INTEGER NOT NULL DEFAULT 1 CHECK (tier_colors_enabled IN (0, 1)),
          FOREIGN KEY (current_workbook_id) REFERENCES workbooks(id) ON DELETE SET NULL
        );

        CREATE TABLE workbooks (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          name TEXT NOT NULL COLLATE NOCASE UNIQUE CHECK (trim(name) <> ''),
          vocabulary_kind TEXT NOT NULL CHECK (vocabulary_kind IN ('preset_language', 'other_language', 'non_language')),
          vocabulary_label TEXT NOT NULL CHECK (trim(vocabulary_label) <> ''),
          vocabulary_language_code TEXT NULL,
          preset_enabled INTEGER NOT NULL DEFAULT 0 CHECK (preset_enabled IN (0, 1)),
          pos_enabled INTEGER NOT NULL DEFAULT 0 CHECK (pos_enabled IN (0, 1)),
          created_at TEXT NOT NULL,
          updated_at TEXT NOT NULL,
          CHECK (
            (vocabulary_kind = 'preset_language' AND vocabulary_language_code IS NOT NULL)
            OR (vocabulary_kind <> 'preset_language' AND vocabulary_language_code IS NULL)
          )
        );

        CREATE TABLE workbook_fields (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          workbook_id INTEGER NOT NULL,
          field_key TEXT NOT NULL CHECK (trim(field_key) <> ''),
          role TEXT NOT NULL CHECK (role IN ('meaning', 'optional')),
          position INTEGER NOT NULL CHECK (position >= 1),
          label TEXT NOT NULL CHECK (trim(label) <> ''),
          language_code TEXT NULL,
          is_required INTEGER NOT NULL DEFAULT 0 CHECK (is_required IN (0, 1)),
          is_visible INTEGER NOT NULL DEFAULT 0 CHECK (is_visible IN (0, 1)),
          provenance TEXT NOT NULL DEFAULT 'custom' CHECK (provenance IN ('preset', 'custom')),
          UNIQUE (workbook_id, field_key),
          UNIQUE (workbook_id, role, position),
          UNIQUE (id, workbook_id),
          FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE
        );

        CREATE TABLE entries (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          workbook_id INTEGER NOT NULL,
          vocabulary TEXT NOT NULL CHECK (trim(vocabulary) <> ''),
          created_at TEXT NOT NULL,
          updated_at TEXT NOT NULL,
          UNIQUE (id, workbook_id),
          FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE
        );

        CREATE TABLE entry_field_values (
          entry_id INTEGER NOT NULL,
          field_id INTEGER NOT NULL,
          workbook_id INTEGER NOT NULL,
          value TEXT NOT NULL DEFAULT '',
          PRIMARY KEY (entry_id, field_id),
          FOREIGN KEY (entry_id, workbook_id) REFERENCES entries(id, workbook_id) ON DELETE CASCADE,
          FOREIGN KEY (field_id, workbook_id) REFERENCES workbook_fields(id, workbook_id) ON DELETE CASCADE
        );

        CREATE TABLE pos_tags (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          workbook_id INTEGER NOT NULL,
          name TEXT NOT NULL COLLATE NOCASE CHECK (trim(name) <> ''),
          is_predefined INTEGER NOT NULL DEFAULT 0 CHECK (is_predefined IN (0, 1)),
          UNIQUE (workbook_id, name),
          UNIQUE (id, workbook_id),
          FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE
        );

        CREATE TABLE entry_pos_tags (
          entry_id INTEGER NOT NULL,
          tag_id INTEGER NOT NULL,
          workbook_id INTEGER NOT NULL,
          PRIMARY KEY (entry_id, tag_id),
          FOREIGN KEY (entry_id, workbook_id) REFERENCES entries(id, workbook_id) ON DELETE CASCADE,
          FOREIGN KEY (tag_id, workbook_id) REFERENCES pos_tags(id, workbook_id) ON DELETE CASCADE
        );

        CREATE TABLE entry_stats (
          entry_id INTEGER PRIMARY KEY,
          test_count INTEGER NOT NULL DEFAULT 0 CHECK (test_count >= 0),
          error_count INTEGER NOT NULL DEFAULT 0 CHECK (error_count BETWEEN 0 AND 3),
          last_tested TEXT NULL,
          next_test_deadline TEXT NULL,
          FOREIGN KEY (entry_id) REFERENCES entries(id) ON DELETE CASCADE
        );

        CREATE INDEX idx_entries_workbook_id ON entries(workbook_id, id);
        CREATE INDEX idx_fields_workbook_order ON workbook_fields(workbook_id, role, position);
        CREATE INDEX idx_entry_values_workbook ON entry_field_values(workbook_id, entry_id);
        CREATE INDEX idx_entry_pos_workbook ON entry_pos_tags(workbook_id, entry_id);

        INSERT INTO app_settings (singleton_id, current_workbook_id, tier_colors_enabled)
        VALUES (1, NULL, 1);
      `);
    },
  },
  {
    version: 2,
    apply(db) {
      db.exec(`
        CREATE TABLE tag_types (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          workbook_id INTEGER NOT NULL,
          name TEXT NOT NULL COLLATE NOCASE CHECK (trim(name) <> ''),
          position INTEGER NOT NULL CHECK (position >= 1),
          UNIQUE (workbook_id, name),
          UNIQUE (workbook_id, position),
          UNIQUE (id, workbook_id),
          FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE
        );

        CREATE TABLE tags (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          tag_type_id INTEGER NOT NULL,
          workbook_id INTEGER NOT NULL,
          name TEXT NOT NULL COLLATE NOCASE CHECK (trim(name) <> ''),
          UNIQUE (tag_type_id, name),
          UNIQUE (id, workbook_id),
          FOREIGN KEY (tag_type_id, workbook_id) REFERENCES tag_types(id, workbook_id) ON DELETE CASCADE
        );

        CREATE TABLE entry_tags (
          entry_id INTEGER NOT NULL,
          tag_id INTEGER NOT NULL,
          workbook_id INTEGER NOT NULL,
          PRIMARY KEY (entry_id, tag_id),
          FOREIGN KEY (entry_id, workbook_id) REFERENCES entries(id, workbook_id) ON DELETE CASCADE,
          FOREIGN KEY (tag_id, workbook_id) REFERENCES tags(id, workbook_id) ON DELETE CASCADE
        );
      `);

      const workbooks = db.prepare(`SELECT w.id, w.pos_enabled,
        EXISTS(SELECT 1 FROM pos_tags p WHERE p.workbook_id = w.id) AS has_tags
        FROM workbooks w ORDER BY w.id`).all() as Array<{ id: number; pos_enabled: number; has_tags: number }>;
      const addType = db.prepare("INSERT INTO tag_types (workbook_id, name, position) VALUES (?, 'Part of Speech', 1)");
      const copyTags = db.prepare("INSERT INTO tags (id, tag_type_id, workbook_id, name) SELECT id, ?, workbook_id, name FROM pos_tags WHERE workbook_id = ? ORDER BY id");
      for (const workbook of workbooks) {
        if (!Number(workbook.pos_enabled) && !Number(workbook.has_tags)) continue;
        const result = addType.run(Number(workbook.id));
        copyTags.run(Number(result.lastInsertRowid), Number(workbook.id));
      }
      db.exec(`
        INSERT INTO entry_tags (entry_id, tag_id, workbook_id)
        SELECT entry_id, tag_id, workbook_id FROM entry_pos_tags;

        DROP TABLE entry_pos_tags;
        DROP TABLE pos_tags;
        ALTER TABLE workbooks DROP COLUMN pos_enabled;

        CREATE INDEX idx_tag_types_workbook_order ON tag_types(workbook_id, position);
        CREATE INDEX idx_tags_type_name ON tags(tag_type_id, name);
        CREATE INDEX idx_entry_tags_workbook ON entry_tags(workbook_id, entry_id);
      `);
    },
  },
  {
    version: 3,
    apply(db) {
      db.exec(`
        ALTER TABLE tag_types
        ADD COLUMN is_visible INTEGER NOT NULL DEFAULT 0 CHECK (is_visible IN (0, 1));
      `);
    },
  },
  {
    version: 4,
    apply(db) {
      db.exec(`
        ALTER TABLE workbooks
        ADD COLUMN import_file_path TEXT NULL;
      `);
    },
  },
  {
    version: 5,
    apply(db) {
      const entries = db.prepare(`SELECT entry_id, last_tested, error_count FROM entry_stats
        WHERE last_tested IS NOT NULL AND next_test_deadline IS NULL ORDER BY entry_id`).all() as Array<{
          entry_id: number; last_tested: string; error_count: number;
        }>;
      const update = db.prepare("UPDATE entry_stats SET next_test_deadline = ? WHERE entry_id = ?");
      for (const entry of entries) {
        let deadline: string;
        try { deadline = reviewDeadline(entry.last_tested, entry.error_count); }
        catch { throw new Error(`Cannot repair deadline for entry #${entry.entry_id}: invalid last-tested date.`); }
        update.run(deadline, entry.entry_id);
      }
    },
  },
  {
    version: 6,
    apply(db) {
      db.exec(`
      ALTER TABLE workbooks ADD COLUMN daily_goal INTEGER NULL
        CHECK (daily_goal IS NULL OR (typeof(daily_goal) = 'integer' AND daily_goal > 0 AND daily_goal <= 9007199254740991));
      CREATE TABLE workbook_daily_practice (
        workbook_id INTEGER NOT NULL,
        practice_day TEXT NOT NULL,
        practice_count INTEGER NOT NULL CHECK (practice_count >= 0),
        PRIMARY KEY (workbook_id, practice_day),
        FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE
      );
      `);
    },
  },
];

SCHEMA_MIGRATIONS.push({
  version: 7,
  apply(db) {
    db.exec(`ALTER TABLE workbook_fields ADD COLUMN preset_key TEXT NULL;
      ALTER TABLE workbook_fields ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0, 1));
      CREATE UNIQUE INDEX idx_fields_preset_identity ON workbook_fields(workbook_id, preset_key) WHERE preset_key IS NOT NULL;`);
    const workbooks = db.prepare("SELECT id, vocabulary_language_code FROM workbooks WHERE vocabulary_kind = 'preset_language' ORDER BY id").all() as Array<{ id: number; vocabulary_language_code: string }>;
    for (const workbook of workbooks) {
      const definitions = LANGUAGE_PRESET_DEFINITIONS[workbook.vocabulary_language_code]?.attributes.filter((definition) => definition.key !== VERB_PAIR_PRESET.key);
      if (!definitions) continue;
      const fields = db.prepare("SELECT id, field_key, label, provenance, position FROM workbook_fields WHERE workbook_id = ? AND role = 'optional' ORDER BY position, id").all(workbook.id) as Array<{ id: number; field_key: string; label: string; provenance: string; position: number }>;
      const usedKeys = new Set((db.prepare("SELECT field_key FROM workbook_fields WHERE workbook_id = ?").all(workbook.id) as Array<{ field_key: string }>).map((field) => field.field_key));
      const reservedIds = new Set(fields.filter((field) => field.provenance === "preset" && definitions.some((definition) => definition.key === field.field_key)).map((field) => field.id));
      const promoted = new Set<number>();
      const maxPosition = fields.reduce((max, field) => Math.max(max, field.position), 0);
      db.prepare("UPDATE workbook_fields SET position = position + ? WHERE workbook_id = ? AND role = 'optional'").run(maxPosition + definitions.length + 1, workbook.id);
      for (const [index, definition] of definitions.entries()) {
        const available = fields.filter((field) => !promoted.has(field.id));
        const candidate = available.find((field) => field.provenance === "preset" && field.field_key === definition.key)
          ?? available.find((field) => {
            if (reservedIds.has(field.id)) return false;
            const label = field.label.trim().toLocaleLowerCase();
            return label === definition.label.toLocaleLowerCase() || (definition.key === "kana" && label === "kana");
          });
        if (candidate) {
          promoted.add(candidate.id);
          const label = definition.key === "kana" && candidate.label.trim().toLocaleLowerCase() === "kana" ? definition.label : candidate.label;
          db.prepare("UPDATE workbook_fields SET preset_key = ?, provenance = 'preset', position = ?, label = ? WHERE id = ?").run(definition.key, index + 1, label, candidate.id);
        } else {
          let key = definition.key;
          let suffix = 2;
          while (usedKeys.has(key)) key = `${definition.key}_${suffix++}`;
          usedKeys.add(key);
          const result = db.prepare("INSERT INTO workbook_fields (workbook_id, field_key, role, position, label, language_code, provenance, preset_key) VALUES (?, ?, 'optional', ?, ?, ?, 'preset', ?)").run(workbook.id, key, index + 1, definition.label, definition.languageCode, definition.key);
          db.prepare("INSERT INTO entry_field_values (entry_id, field_id, workbook_id, value) SELECT id, ?, ?, '' FROM entries WHERE workbook_id = ?").run(Number(result.lastInsertRowid), workbook.id, workbook.id);
        }
      }
      fields.filter((field) => !promoted.has(field.id)).forEach((field, index) => {
        db.prepare("UPDATE workbook_fields SET position = ?, provenance = 'custom' WHERE id = ?").run(definitions.length + index + 1, field.id);
      });
      db.prepare("UPDATE workbooks SET preset_enabled = 1 WHERE id = ?").run(workbook.id);
    }
  },
});

SCHEMA_MIGRATIONS.push({
  version: 8,
  apply(db) {
    db.exec(`ALTER TABLE workbook_daily_practice ADD COLUMN goal_snapshot INTEGER NULL
      CHECK (goal_snapshot IS NULL OR (typeof(goal_snapshot) = 'integer' AND goal_snapshot > 0 AND goal_snapshot <= 9007199254740991));
      UPDATE workbook_daily_practice SET goal_snapshot =
        (SELECT daily_goal FROM workbooks WHERE workbooks.id = workbook_daily_practice.workbook_id);`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 9,
  apply(db) {
    db.exec(`ALTER TABLE app_settings ADD COLUMN workbook_progress_enabled INTEGER NOT NULL DEFAULT 1
      CHECK (workbook_progress_enabled IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 10,
  apply(db) {
    db.exec(`ALTER TABLE workbooks ADD COLUMN list_order TEXT NOT NULL DEFAULT 'add_asc'
      CHECK (list_order IN ('add_asc', 'add_desc', 'error_asc', 'error_desc'));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 11,
  apply(db) {
    db.exec("UPDATE workbook_fields SET is_required = 0 WHERE role = 'meaning'");
  },
});

SCHEMA_MIGRATIONS.push({
  version: 12,
  apply(db) {
    db.exec(`ALTER TABLE app_settings ADD COLUMN tts_provider_id TEXT NOT NULL DEFAULT 'windows-sapi-ja'
      CHECK (trim(tts_provider_id) <> '');`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 13,
  apply(db) {
    db.exec(`ALTER TABLE app_settings ADD COLUMN tts_enabled INTEGER NOT NULL DEFAULT 1
      CHECK (tts_enabled IN (0, 1));
      UPDATE app_settings SET tts_enabled = 0, tts_provider_id = 'windows-sapi-ja'
      WHERE tts_provider_id = 'null';`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 14,
  apply(db) {
    const { key, label, languageCode } = VERB_PAIR_PRESET;
    const workbooks = db.prepare(`SELECT id FROM workbooks
      WHERE vocabulary_kind = 'preset_language' AND vocabulary_language_code = ?
      AND NOT EXISTS (SELECT 1 FROM workbook_fields WHERE workbook_id = workbooks.id AND preset_key = ?)`)
      .all(languageCode, key) as Array<{ id: number }>;
    const findMatchingField = db.prepare(`SELECT id FROM workbook_fields
      WHERE workbook_id = ? AND role = 'optional' AND preset_key IS NULL AND trim(label) = ? COLLATE NOCASE
      ORDER BY position LIMIT 1`);
    const promote = db.prepare(`UPDATE workbook_fields SET preset_key = ?, provenance = 'preset', is_required = 0
      WHERE id = ?`);
    const findKey = db.prepare("SELECT 1 FROM workbook_fields WHERE workbook_id = ? AND field_key = ?");
    const insert = db.prepare(`INSERT INTO workbook_fields
      (workbook_id, field_key, role, position, label, language_code, provenance, preset_key)
      SELECT ?, ?, 'optional', COALESCE(MAX(position), 0) + 1, ?, ?, 'preset', ?
      FROM workbook_fields WHERE workbook_id = ? AND role = 'optional'`);
    const backfill = db.prepare(`INSERT INTO entry_field_values (entry_id, field_id, workbook_id, value)
      SELECT id, ?, workbook_id, '' FROM entries WHERE workbook_id = ?`);
    for (const { id } of workbooks) {
      const existing = findMatchingField.get(id, label) as { id: number } | undefined;
      if (existing) {
        promote.run(key, existing.id);
        continue;
      }
      let fieldKey = key;
      let suffix = 2;
      while (findKey.get(id, fieldKey)) fieldKey = `${key}_${suffix++}`;
      const result = insert.run(id, fieldKey, label, languageCode, key, id);
      backfill.run(result.lastInsertRowid, id);
    }
  },
});

SCHEMA_MIGRATIONS.push({
  version: 15,
  apply(db) {
    db.exec(`ALTER TABLE app_settings ADD COLUMN tier_selection_enabled INTEGER NOT NULL DEFAULT 0
      CHECK (tier_selection_enabled IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 16,
  apply(db) {
    db.exec(`ALTER TABLE workbooks ADD COLUMN import_source TEXT NOT NULL DEFAULT 'file'
      CHECK (import_source IN ('file', 'paste'));
      ALTER TABLE workbooks ADD COLUMN import_preserve_test_data INTEGER NOT NULL DEFAULT 1
      CHECK (import_preserve_test_data IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 17,
  apply(db) {
    // correct_streak is not shown yet; past streaks cannot be rebuilt, so it is recorded from here on.
    db.exec(`ALTER TABLE entry_stats ADD COLUMN is_blue INTEGER NOT NULL DEFAULT 0
      CHECK (is_blue IN (0, 1));
      ALTER TABLE entry_stats ADD COLUMN correct_streak INTEGER NOT NULL DEFAULT 0
      CHECK (correct_streak >= 0);`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 18,
  apply(db) {
    db.exec("ALTER TABLE entry_stats RENAME COLUMN is_blue TO is_starred");
  },
});

SCHEMA_MIGRATIONS.push({
  version: 19,
  apply(db) {
    db.exec(`ALTER TABLE app_settings ADD COLUMN list_stars_enabled INTEGER NOT NULL DEFAULT 1
      CHECK (list_stars_enabled IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 20,
  apply(db) {
    db.exec(`ALTER TABLE entry_stats ADD COLUMN review_soon INTEGER NOT NULL DEFAULT 0
      CHECK (review_soon IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 21,
  apply(db) {
    db.exec(`ALTER TABLE app_settings ADD COLUMN list_review_marks_enabled INTEGER NOT NULL DEFAULT 1
      CHECK (list_review_marks_enabled IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 22,
  apply(db) {
    db.exec(`ALTER TABLE workbooks ADD COLUMN longer_waits INTEGER NOT NULL DEFAULT 1
      CHECK (longer_waits IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 23,
  apply(db) {
    // Until now every test asked for the meaning. Only the last one is known: it was right if the word has no errors or a streak.
    db.exec(`
      CREATE TABLE entry_test_history (
        id INTEGER PRIMARY KEY,
        entry_id INTEGER NOT NULL,
        test_type TEXT NOT NULL,
        practice_day TEXT NOT NULL,
        wrong_answers INTEGER NOT NULL CHECK (wrong_answers >= 0),
        FOREIGN KEY (entry_id) REFERENCES entries(id) ON DELETE CASCADE
      );
      CREATE INDEX entry_test_history_entry ON entry_test_history (entry_id);
      INSERT INTO entry_test_history (entry_id, test_type, practice_day, wrong_answers)
        SELECT entry_id, 'meaning', CASE WHEN length(last_tested) = 10 THEN last_tested ELSE COALESCE(date(last_tested, 'localtime'), last_tested) END,
          CASE WHEN error_count = 0 OR correct_streak > 0 THEN 0 ELSE 1 END
        FROM entry_stats WHERE last_tested IS NOT NULL ORDER BY last_tested, entry_id;
      ALTER TABLE workbooks ADD COLUMN test_types TEXT NOT NULL DEFAULT 'meaning,sentence' CHECK (test_types <> '');
      ALTER TABLE workbooks ADD COLUMN test_words INTEGER NOT NULL DEFAULT 15 CHECK (test_words > 0);
    `);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 24,
  apply(db) {
    db.exec(`ALTER TABLE app_settings ADD COLUMN profile_chart_enabled INTEGER NOT NULL DEFAULT 1
      CHECK (profile_chart_enabled IN (0, 1));`);
  },
});

SCHEMA_MIGRATIONS.push({
  version: 25,
  apply(db) {
    db.exec("ALTER TABLE workbooks ADD COLUMN test_mode TEXT NOT NULL DEFAULT 'learn' CHECK (test_mode IN ('learn', 'review'));");
  },
});

SCHEMA_MIGRATIONS.push({
  version: 26,
  apply(db) {
    // SQLite cannot change the check of a column, so a new column takes its place.
    db.exec(`
      ALTER TABLE workbooks RENAME COLUMN test_mode TO old_test_mode;
      ALTER TABLE workbooks ADD COLUMN test_mode TEXT NOT NULL DEFAULT 'learn' CHECK (test_mode IN ('learn', 'review', 'auto'));
      UPDATE workbooks SET test_mode = old_test_mode;
      ALTER TABLE workbooks DROP COLUMN old_test_mode;
    `);
  },
});

export function runSchemaMigrations(db: DatabaseSync, migrations: SchemaMigration[] = SCHEMA_MIGRATIONS): void {
  db.exec("PRAGMA foreign_keys = ON");
  if (hasUnsupportedLegacySchema(db)) {
    throw new Error("This database uses an unsupported legacy VocabHelper schema. This release requires a normalized 3.x database.");
  }

  const ordered = [...migrations].sort((a, b) => a.version - b.version);
  const supportedVersion = ordered.at(-1)?.version ?? 0;
  if (tableExists(db, "schema_migrations")) {
    const newestApplied = Number((db.prepare("SELECT MAX(version) AS version FROM schema_migrations").get() as { version: number | null }).version ?? 0);
    if (newestApplied > supportedVersion) {
      throw new Error(`This database uses newer schema version ${newestApplied}; this VocabHelper build supports up to version ${supportedVersion}.`);
    }
  } else {
    db.exec("CREATE TABLE schema_migrations (version INTEGER PRIMARY KEY, applied_at TEXT NOT NULL)");
  }

  const applied = new Set((db.prepare("SELECT version FROM schema_migrations").all() as Array<{ version: number }>).map((row) => Number(row.version)));
  for (const migration of ordered) {
    if (applied.has(migration.version)) continue;
    db.exec("BEGIN IMMEDIATE");
    try {
      migration.apply(db);
      db.prepare("INSERT INTO schema_migrations (version, applied_at) VALUES (?, ?)").run(migration.version, new Date().toISOString());
      db.exec("COMMIT");
    } catch (error) {
      try { db.exec("ROLLBACK"); } catch { /* Preserve the migration error. */ }
      throw new Error(`Database migration ${migration.version} failed: ${error instanceof Error ? error.message : String(error)}`);
    }
  }
}

export function assertDatabaseIntegrity(db: DatabaseSync): void {
  const integrity = db.prepare("PRAGMA integrity_check").get() as { integrity_check?: string } | undefined;
  if (integrity?.integrity_check !== "ok") throw new Error(`SQLite integrity check failed: ${integrity?.integrity_check ?? "unknown error"}`);
  const foreignKeys = db.prepare("PRAGMA foreign_key_check").all();
  if (foreignKeys.length > 0) throw new Error(`SQLite foreign-key check failed with ${foreignKeys.length} violation(s).`);
}
