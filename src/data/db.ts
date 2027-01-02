import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { DatabaseSync } from "node:sqlite";
import { addCalendarDays, correctReviewDays, localCalendarDay, REVIEW_SOON_DAYS, reviewDeadline } from "../domain/calendar.js";
import { runSchemaMigrations } from "./schema.js";
import { LANGUAGE_PRESET_DEFINITIONS, VERB_PAIR_PRESET } from "../domain/language-presets.js";
import { createPresetAttributes, isActiveAttribute } from "../domain/attributes.js";
import { entryContentMatches, planImport, preserveInactiveAttributes } from "../domain/import-plan.js";
import { LIST_ORDER_OPTIONS, type ListOrder } from "../domain/list-order.js";
import { alignEntries, type OtherWords } from "../domain/other-words.js";
import { newWordsLeft, planQuestions, TEST_MODES, TEST_TYPES, typeResults, wordsForMode, type PracticeWord, type Question, type TestMode, type TestSettings, type TestType, type TypeHistory, type TypeResult, type TypeScore } from "../domain/questions.js";
import type { SavedWord } from "../domain/saved-words.js";
import { knownStreak, LIKELY_KNOWN_STREAK, nextStreak } from "../domain/streak.js";
export { LANGUAGE_PRESET_DEFINITIONS } from "../domain/language-presets.js";
export type { LanguagePresetDefinition } from "../domain/language-presets.js";

export type VocabularyKind = "preset_language" | "other_language" | "non_language";
export type MeaningAttribute = { id?: number; key?: string; position: number; label: string; languageCode: string | null; visible?: boolean };
export type MetadataAttribute = { id?: number; key: string; role?: "vocabulary" | "meaning" | "optional"; label: string; languageCode: string | null; required: boolean; visible: boolean; displayOrder: number; provenance?: "preset" | "custom"; presetKey?: string | null; active?: boolean };
export type Tag = { id: number; tagTypeId: number; name: string };
export type TagType = { id: number; workbookId: number; name: string; position: number; visible: boolean; tags: Tag[] };
export type TagDraft = { id?: number; name: string };
export type TagTypeDraft = { id?: number; name: string; visible: boolean; tags: TagDraft[] };
export type WorkbookConfigurationInput = {
  name: string;
  vocabularyKind: VocabularyKind;
  vocabularyLabel: string;
  vocabularyLanguageCode: string | null;
  presetAttributes: MetadataAttribute[];
  meaningAttributes: MeaningAttribute[];
  optionalAttributes: MetadataAttribute[];
  tagTypes: TagTypeDraft[];
};
export type CreateWorkbookInput = WorkbookConfigurationInput;
/** What a new workbook starts with besides its fields and tags. */
export type NewWorkbookSettings = { dailyGoal?: number | null; /** Takes the import, test, review, and list order settings of this workbook. */ copyFrom?: number };
export type WorkbookUpdateImpact = { populatedFields: Array<{ key: string; label: string; valueCount: number }> };
export type MeaningPromotionImpact = { emptyEntryCount: number };
export type WorkbookAttributesDraft = { vocabularyLabel: string; fields: MetadataAttribute[] };
export type WorkbookTagsDraft = { types: TagTypeDraft[] };
export type TtsSettings = { enabled: boolean; providerId: string };
export type AppearanceSettings = { tierColors: boolean; tierSelection: boolean; listStars: boolean; listReviewMarks: boolean; homepageProgress: boolean };
export type ImportSource = "file" | "paste";
/** How /import starts. Each import can still choose differently. */
export type ImportDefaults = { source: ImportSource; preserveTestData: boolean };
export type WorkbookSettingsChanges = {
  name?: string;
  attributes?: WorkbookAttributesDraft;
  tags?: WorkbookTagsDraft;
  importFilePath?: string | null;
  importDefaults?: ImportDefaults;
  dailyGoal?: number | null;
  longerWaits?: boolean;
  test?: TestSettings;
  appearance?: AppearanceSettings;
  tts?: TtsSettings;
};
export type TagUpdateImpact = { removals: Array<{ typeName: string; tagName: string | null; tagCount: number; assignmentCount: number; entryCount: number }> };
export type WorkbookRow = {
  id: number; name: string; wordCount: number; createdAt: string;
  vocabularyLabel: string; vocabularyLanguageCode: string | null;
  vocabularyKind: VocabularyKind;
  importFilePath: string | null;
  importDefaults: ImportDefaults;
  listOrder: ListOrder;
  dailyGoal: number | null; todayPracticeCount: number;
  /** Whether words answered correctly several sessions in a row wait longer for their next test. */
  longerWaits: boolean;
  testSettings: TestSettings;
  meaningAttributes: MeaningAttribute[]; metadataAttributes: MetadataAttribute[];
};
/** A workbook in the menu: `dueCount` is tested words whose next test day has come, `newCount` words never tested. The yellow and red counts are tested words in those tiers, and starred words are in neither. */
export type WorkbookSummary = WorkbookRow & { dueCount: number; newCount: number; yellowCount: number; redCount: number; starredCount: number };
export type EntryRow = {
  id: number; workbookId: number; vocabulary: string; meaning: string; meanings: string[];
  kanaText: string | null; attributes: Record<string, string>; tags: Tag[];
  createdAt: string; updatedAt: string; testCount: number; errorCount: number;
  tier: "gray" | "green" | "yellow" | "red"; /** Sessions in a row whose first answer was correct. */ correctStreak: number; starred: boolean; /** The △ mark: a tested word is reviewed soon, and a new one is learned before the other new ones. */ reviewSoon: boolean; lastTested: string | null; nextTestDeadline: string | null;
};
/** An entry that another one can point to, with what its own page would say. Fields that are empty or turned off are empty texts. */
export type RelatedEntry = { id: number; workbookId: number; vocabulary: string; meaning: string; kana: string; collocations: string; verbPair: string };
/**
 * Without `type`, the test asked for the meaning. Without `starred`, the entry keeps its star; a mistake always removes it. Without
 * `reviewSoon`, the review-soon mark is cleared.
 */
export type PracticeSessionResult = { entryId: number; type?: TestType; answers: boolean[]; starred?: boolean; reviewSoon?: boolean };
export type DailyPracticeRow = { day: string; practiceCount: number; goalSnapshot: number | null };

export type ImportEntryInput = { vocabulary: string; meanings: string[]; attributes: Record<string, string>; tagIds: number[] };
export type EntryUpdateOptions = { preserveTestData?: boolean };
export type ImportOptions = EntryUpdateOptions & { /** Records that are not imported. They still show which saved words the others are not about. */ leftOut?: ImportEntryInput[] };
export type ImportResult = { added: number; updated: number; unchanged: number; entries: EntryRow[] };
export class WorkbookDataLossError extends Error {
  constructor(readonly impact: WorkbookUpdateImpact) {
    super("This change removes populated workbook fields and requires confirmation.");
  }
}
export class TagDataLossError extends Error {
  constructor(readonly impact: TagUpdateImpact) {
    super("This change removes assigned tags and requires confirmation.");
  }
}
export class ValidationError extends Error {}

const MODULE_DIRECTORY = dirname(fileURLToPath(import.meta.url));

export function defaultDbPath(): string {
  return process.env.VOCAB_HELPER_DB_PATH?.trim() || resolve(MODULE_DIRECTORY, "..", "..", "vocab.db");
}

function trimRequired(value: string, label: string): string {
  const cleaned = value.trim();
  if (!cleaned) throw new ValidationError(`${label} is required.`);
  return cleaned;
}
function assertDailyGoal(goal: number | null): void {
  if (goal !== null && (!Number.isSafeInteger(goal) || goal <= 0)) throw new ValidationError("Daily goal must be a positive whole number, or empty for no goal.");
}
function trimOptional(value: string | null | undefined): string | null { return value?.trim() || null; }
function tierFor(testCount: number, errorCount: number): EntryRow["tier"] {
  if (testCount <= 0) return "gray";
  if (errorCount <= 0) return "green";
  return errorCount <= 2 ? "yellow" : "red";
}
/** The local day of an entry's next test. Old databases may hold a timestamp instead of a date. */
const DEADLINE_DAY_SQL = "(CASE WHEN length(s.next_test_deadline) = 10 THEN s.next_test_deadline ELSE date(s.next_test_deadline, 'localtime') END)";
function shuffled<T>(items: readonly T[]): T[] {
  return items.map((item) => ({ item, place: Math.random() })).sort((left, right) => left.place - right.place).map(({ item }) => item);
}
function transaction<T>(db: DatabaseSync, work: () => T): T {
  db.exec("BEGIN IMMEDIATE");
  try { const result = work(); db.exec("COMMIT"); return result; }
  catch (error) { try { db.exec("ROLLBACK"); } catch { /* Preserve the original error. */ } throw error; }
}

export class VocabularyRepository {
  private readonly db: DatabaseSync;
  private closed = false;

  constructor(dbPath: string = defaultDbPath()) {
    this.db = new DatabaseSync(dbPath);
    try {
      runSchemaMigrations(this.db);
    } catch (error) {
      this.db.close();
      this.closed = true;
      throw error;
    }
  }
  close(): void { if (!this.closed) this.db.close(); this.closed = true; }
  initialize(): void { runSchemaMigrations(this.db); }

  listWorkbooks(): WorkbookSummary[] {
    const today = localCalendarDay();
    const rows = this.db.prepare(`SELECT w.*, COUNT(e.id) AS word_count, COALESCE(p.practice_count, 0) AS today_practice_count,
        COUNT(CASE WHEN s.last_tested IS NOT NULL AND ${DEADLINE_DAY_SQL} <= ? THEN 1 END) AS due_count,
        COUNT(CASE WHEN s.entry_id IS NOT NULL AND s.last_tested IS NULL THEN 1 END) AS new_count,
        COUNT(CASE WHEN s.last_tested IS NOT NULL AND s.error_count BETWEEN 1 AND 2 THEN 1 END) AS yellow_count,
        COUNT(CASE WHEN s.last_tested IS NOT NULL AND s.error_count > 2 THEN 1 END) AS red_count,
        COUNT(CASE WHEN s.last_tested IS NOT NULL AND s.error_count = 0 AND s.is_starred = 1 THEN 1 END) AS starred_count
      FROM workbooks w LEFT JOIN entries e ON e.workbook_id = w.id LEFT JOIN entry_stats s ON s.entry_id = e.id
      LEFT JOIN workbook_daily_practice p ON p.workbook_id = w.id AND p.practice_day = ?
      GROUP BY w.id ORDER BY w.id`).all(today, today) as Record<string, unknown>[];
    return rows.map((row) => ({ ...this.hydrateWorkbook(row), dueCount: Number(row.due_count), newCount: Number(row.new_count), yellowCount: Number(row.yellow_count), redCount: Number(row.red_count), starredCount: Number(row.starred_count) }));
  }
  getWorkbook(workbookId: number): WorkbookRow | null {
    const row = this.db.prepare(`SELECT w.*, COUNT(e.id) AS word_count, COALESCE(p.practice_count, 0) AS today_practice_count
      FROM workbooks w LEFT JOIN entries e ON e.workbook_id = w.id
      LEFT JOIN workbook_daily_practice p ON p.workbook_id = w.id AND p.practice_day = ?
      WHERE w.id = ? GROUP BY w.id`).get(localCalendarDay(), workbookId) as Record<string, unknown> | undefined;
    return row ? this.hydrateWorkbook(row) : null;
  }
  listMeaningAttributes(workbookId: number): MeaningAttribute[] { return this.requireWorkbook(workbookId).meaningAttributes; }

  createConfiguredWorkbook(input: WorkbookConfigurationInput, { dailyGoal = null, copyFrom }: NewWorkbookSettings = {}): WorkbookRow {
    const config = this.normalizeConfiguration(input);
    assertDailyGoal(dailyGoal);
    const now = new Date().toISOString();
    const workbookId = transaction(this.db, () => {
      const result = this.db.prepare(`INSERT INTO workbooks
        (name, vocabulary_kind, vocabulary_label, vocabulary_language_code, preset_enabled, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)`)
        .run(config.name, config.vocabularyKind, config.vocabularyLabel, config.vocabularyLanguageCode, config.vocabularyKind === "preset_language" ? 1 : 0, now, now);
      const id = Number(result.lastInsertRowid);
      this.writeFields(id, config);
      this.writeInitialTagTypes(id, config.tagTypes);
      if (dailyGoal !== null) this.writeSetWorkbookDailyGoal(id, dailyGoal);
      if (copyFrom !== undefined) {
        const columns = "import_file_path, import_source, import_preserve_test_data, list_order, longer_waits, test_mode, test_types, test_words";
        this.db.prepare(`UPDATE workbooks SET (${columns}) = (SELECT ${columns} FROM workbooks WHERE id = ?) WHERE id = ?`).run(this.requireWorkbook(copyFrom).id, id);
      }
      this.db.prepare("UPDATE app_settings SET current_workbook_id = COALESCE(current_workbook_id, ?) WHERE singleton_id = 1").run(id);
      return id;
    });
    return this.requireWorkbook(workbookId);
  }
  createWorkbook(name: string, vocabularyLabel = "Vocabulary", vocabularyLanguageCode: string | null = null, meaningAttributes: MeaningAttribute[] = [{ position: 1, label: "Primary Meaning", languageCode: null }]): WorkbookRow {
    vocabularyLanguageCode = trimOptional(vocabularyLanguageCode)?.toUpperCase() ?? null;
    const kind: VocabularyKind = vocabularyLanguageCode ? "preset_language" : "non_language";
    const preset = vocabularyLanguageCode ? LANGUAGE_PRESET_DEFINITIONS[vocabularyLanguageCode] : undefined;
    return this.createConfiguredWorkbook({
      name, vocabularyKind: kind, vocabularyLabel, vocabularyLanguageCode, meaningAttributes,
      presetAttributes: createPresetAttributes(vocabularyLanguageCode), optionalAttributes: [],
      tagTypes: kind === "non_language" ? [] : [{ name: "Part of Speech", visible: false, tags: (preset?.partOfSpeechTags ?? []).map((tagName) => ({ name: tagName })) }],
    });
  }

  previewWorkbookUpdate(workbookId: number, input: WorkbookConfigurationInput): WorkbookUpdateImpact {
    this.requireWorkbook(workbookId);
    const config = this.normalizeConfiguration(input, workbookId);
    this.assertPresetMembership(workbookId, [...config.presetAttributes, ...config.optionalAttributes]);
    const retainedIds = new Set([...config.meaningAttributes, ...config.presetAttributes, ...config.optionalAttributes].flatMap((field) => field.id === undefined ? [] : [field.id]));
    const retainedKeys = new Set([...config.meaningAttributes.map((field) => field.key ?? `meaning_${field.position}`), ...[...config.presetAttributes, ...config.optionalAttributes].map((field) => field.key)]);
    const rows = this.db.prepare(`SELECT f.id, f.field_key, f.label, COUNT(CASE WHEN trim(v.value) <> '' THEN 1 END) AS value_count
      FROM workbook_fields f LEFT JOIN entry_field_values v ON v.field_id = f.id
      WHERE f.workbook_id = ? GROUP BY f.id ORDER BY f.role, f.position`).all(workbookId) as Record<string, unknown>[];
    return { populatedFields: rows.filter((row) => !retainedIds.has(Number(row.id)) && !retainedKeys.has(String(row.field_key)) && Number(row.value_count) > 0)
      .map((row) => ({ key: String(row.field_key), label: String(row.label), valueCount: Number(row.value_count) })) };
  }

  updateConfiguredWorkbook(workbookId: number, input: WorkbookConfigurationInput, confirmDataLoss = false): WorkbookRow {
    const config = this.normalizeConfiguration(input, workbookId);
    const current = this.requireWorkbook(workbookId);
    if (config.vocabularyKind !== current.vocabularyKind || config.vocabularyLanguageCode !== current.vocabularyLanguageCode) {
      throw new ValidationError("Workbook type cannot be changed after creation.");
    }
    this.assertPresetMembership(workbookId, [...config.meaningAttributes.map((field) => ({ ...field, key: field.key ?? `meaning_${field.position}`, role: "meaning" as const, required: false, visible: field.visible ?? field.position === 1, displayOrder: field.position })), ...config.presetAttributes, ...config.optionalAttributes]);
    transaction(this.db, () => {
      const impact = this.previewWorkbookUpdate(workbookId, config);
      if (impact.populatedFields.length > 0 && !confirmDataLoss) throw new WorkbookDataLossError(impact);
      this.db.prepare(`UPDATE workbooks SET name = ?, vocabulary_kind = ?, vocabulary_label = ?, vocabulary_language_code = ?,
        preset_enabled = ?, updated_at = ? WHERE id = ?`)
        .run(config.name, config.vocabularyKind, config.vocabularyLabel, config.vocabularyLanguageCode, config.vocabularyKind === "preset_language" ? 1 : 0, new Date().toISOString(), workbookId);
      this.syncFields(workbookId, config);
    });
    return this.requireWorkbook(workbookId);
  }
  updateWorkbookSettings(workbookId: number, name: string, vocabularyLabel: string, vocabularyLanguageCode: string | null, meaningAttributes: MeaningAttribute[]): WorkbookRow {
    const current = this.requireWorkbook(workbookId);
    return this.updateConfiguredWorkbook(workbookId, {
      name, vocabularyLabel, vocabularyLanguageCode, meaningAttributes,
      vocabularyKind: vocabularyLanguageCode ? "preset_language" : current.vocabularyKind,
      presetAttributes: current.metadataAttributes.filter((field) => Boolean(field.presetKey)),
      optionalAttributes: current.metadataAttributes.filter((field) => field.role === "optional" && !field.presetKey),
      tagTypes: this.listTagTypes(workbookId).map((type) => ({ id: type.id, name: type.name, visible: type.visible, tags: type.tags.map((tag) => ({ id: tag.id, name: tag.name })) })),
    });
  }

  deleteWorkbook(workbookId: number): number | null {
    this.requireWorkbook(workbookId);
    return transaction(this.db, () => {
      this.db.prepare("DELETE FROM workbooks WHERE id = ?").run(workbookId);
      const current = this.readCurrentWorkbookId();
      const next = current ?? this.firstWorkbookId();
      this.db.prepare("UPDATE app_settings SET current_workbook_id = ? WHERE singleton_id = 1").run(next);
      return next;
    });
  }
  getCurrentWorkbookId(): number | null { return this.readCurrentWorkbookId() ?? this.firstWorkbookId(); }
  setCurrentWorkbookId(workbookId: number): WorkbookRow {
    const workbook = this.requireWorkbook(workbookId);
    this.db.prepare("UPDATE app_settings SET current_workbook_id = ? WHERE singleton_id = 1").run(workbookId);
    return workbook;
  }

  /** The entries of a workbook in its list order, or in `order`. */
  listEntries(workbookId?: number, order?: ListOrder): EntryRow[] {
    const resolved = workbookId ?? this.getCurrentWorkbookId();
    if (resolved === null) return [];
    const workbook = this.requireWorkbook(resolved);
    const orderBy: Record<ListOrder, string> = {
      add_asc: "e.id ASC",
      add_desc: "e.id DESC",
      error_asc: "(s.test_count = 0) ASC, CASE WHEN s.test_count > 0 THEN s.error_count END ASC, e.id ASC",
      error_desc: "(s.test_count = 0) DESC, CASE WHEN s.test_count > 0 THEN s.error_count END DESC, e.id ASC",
    };
    return this.readEntries("e.workbook_id = ?", resolved, orderBy[order ?? workbook.listOrder]);
  }
  /** The other workbooks of the same language that have words. */
  listOtherWorkbooks(workbookId: number): WorkbookRow[] {
    const { vocabularyLanguageCode } = this.requireWorkbook(workbookId);
    if (!vocabularyLanguageCode) return [];
    return this.listWorkbooks().filter((other) => other.id !== workbookId && other.vocabularyLanguageCode === vocabularyLanguageCode && other.wordCount > 0);
  }
  /** Every word of those workbooks, in the list order of this one. */
  listOtherWords(workbookId: number): OtherWords {
    const workbook = this.requireWorkbook(workbookId);
    const others = this.listOtherWorkbooks(workbookId);
    return {
      entries: others.flatMap((other) => alignEntries(this.listEntries(other.id, workbook.listOrder), other, workbook)),
      tagTypes: others.flatMap((other) => this.listTagTypes(other.id)),
    };
  }
  /**
   * Entries that `words` name, and entries whose Verb Pair may name this entry, in all workbooks of the same language.
   * Entries of its own workbook come first.
   */
  listRelatedEntries(entryId: number, words: string[]): RelatedEntry[] {
    const { workbookId, vocabulary } = this.requireEntry(entryId);
    const { vocabularyLanguageCode } = this.requireWorkbook(workbookId);
    const spellings = [...new Set(words.flatMap((word) => [word, word.normalize("NFC"), word.normalize("NFD")]))];
    const value = (presetKey: string) => `COALESCE((SELECT v.value FROM entry_field_values v JOIN workbook_fields f ON f.id = v.field_id
      WHERE v.entry_id = e.id AND f.preset_key = '${presetKey}' AND f.is_active = 1), '')`;
    const rows = this.db.prepare(`SELECT e.id, e.workbook_id, e.vocabulary, ${value("kana")} AS kana, ${value("common_collocations")} AS collocations, ${value(VERB_PAIR_PRESET.key)} AS verb_pair,
        COALESCE((SELECT v.value FROM entry_field_values v JOIN workbook_fields f ON f.id = v.field_id WHERE v.entry_id = e.id AND f.role = 'meaning' AND f.position = 1), '') AS meaning
      FROM entries e JOIN workbooks w ON w.id = e.workbook_id
      WHERE (w.id = ? OR w.vocabulary_language_code = ?) AND e.id <> ?
        AND (e.vocabulary IN (${spellings.map(() => "?").join(",")}) OR instr(${value(VERB_PAIR_PRESET.key)}, ?) > 0)
      ORDER BY e.workbook_id <> ?, e.workbook_id, e.id`).all(workbookId, vocabularyLanguageCode, entryId, ...spellings, vocabulary, workbookId) as Record<string, unknown>[];
    return rows.map((row) => ({
      id: Number(row.id), workbookId: Number(row.workbook_id), vocabulary: String(row.vocabulary), meaning: String(row.meaning),
      kana: String(row.kana), collocations: String(row.collocations), verbPair: String(row.verb_pair),
    }));
  }
  /** Every word in the workbooks of the same language, those of this workbook first. */
  listSavedWords(workbookId: number): SavedWord[] {
    const { vocabularyLanguageCode } = this.requireWorkbook(workbookId);
    const rows = this.db.prepare(`SELECT e.id, e.workbook_id, w.name, e.vocabulary, COALESCE(k.value, '') AS kana, COALESCE(m.value, '') AS meaning
      FROM entries e JOIN workbooks w ON w.id = e.workbook_id
      LEFT JOIN workbook_fields kf ON kf.workbook_id = w.id AND kf.preset_key = 'kana' AND kf.is_active = 1
      LEFT JOIN entry_field_values k ON k.entry_id = e.id AND k.field_id = kf.id
      LEFT JOIN workbook_fields mf ON mf.workbook_id = w.id AND mf.role = 'meaning' AND mf.position = 1
      LEFT JOIN entry_field_values m ON m.entry_id = e.id AND m.field_id = mf.id
      WHERE w.id = ? OR w.vocabulary_language_code = ?
      ORDER BY e.workbook_id <> ?, e.workbook_id, e.id`).all(workbookId, vocabularyLanguageCode, workbookId) as Record<string, unknown>[];
    return rows.map((row) => ({ entryId: Number(row.id), workbookId: Number(row.workbook_id), workbookName: String(row.name), vocabulary: String(row.vocabulary), kana: String(row.kana), meaning: String(row.meaning) }));
  }
  setWorkbookListOrder(workbookId: number, order: ListOrder): WorkbookRow {
    this.requireWorkbook(workbookId);
    if (!LIST_ORDER_OPTIONS.some((option) => option.value === order)) throw new ValidationError("Choose a valid list order.");
    this.db.prepare("UPDATE workbooks SET list_order = ? WHERE id = ?").run(order, workbookId);
    return this.requireWorkbook(workbookId);
  }
  countEntries(workbookId?: number): number {
    const row = workbookId === undefined ? this.db.prepare("SELECT COUNT(*) AS count FROM entries").get() : this.db.prepare("SELECT COUNT(*) AS count FROM entries WHERE workbook_id = ?").get(workbookId);
    return Number((row as { count?: number } | undefined)?.count ?? 0);
  }
  getWorkbookProgressEnabled(): boolean {
    return Number((this.db.prepare("SELECT workbook_progress_enabled FROM app_settings WHERE singleton_id = 1").get() as { workbook_progress_enabled: number }).workbook_progress_enabled) === 1;
  }
  setWorkbookProgressEnabled(enabled: boolean): boolean {
    this.db.prepare("UPDATE app_settings SET workbook_progress_enabled = ? WHERE singleton_id = 1").run(enabled ? 1 : 0);
    return enabled;
  }
  getTierColorsEnabled(): boolean {
    return Number((this.db.prepare("SELECT tier_colors_enabled FROM app_settings WHERE singleton_id = 1").get() as { tier_colors_enabled: number }).tier_colors_enabled) === 1;
  }
  setTierColorsEnabled(enabled: boolean): boolean {
    this.db.prepare("UPDATE app_settings SET tier_colors_enabled = ? WHERE singleton_id = 1").run(enabled ? 1 : 0);
    return enabled;
  }
  /** Whether the selected list row has its tier color behind it instead of violet. */
  getTierSelectionEnabled(): boolean {
    return Number((this.db.prepare("SELECT tier_selection_enabled FROM app_settings WHERE singleton_id = 1").get() as { tier_selection_enabled: number }).tier_selection_enabled) === 1;
  }
  setTierSelectionEnabled(enabled: boolean): boolean {
    this.db.prepare("UPDATE app_settings SET tier_selection_enabled = ? WHERE singleton_id = 1").run(enabled ? 1 : 0);
    return enabled;
  }
  /** Whether the vocabulary list shows ★ after starred words. Entry details always show it. */
  getListStarsEnabled(): boolean {
    return Number((this.db.prepare("SELECT list_stars_enabled FROM app_settings WHERE singleton_id = 1").get() as { list_stars_enabled: number }).list_stars_enabled) === 1;
  }
  setListStarsEnabled(enabled: boolean): boolean {
    this.db.prepare("UPDATE app_settings SET list_stars_enabled = ? WHERE singleton_id = 1").run(enabled ? 1 : 0);
    return enabled;
  }
  /** Whether the vocabulary list shows △ after words marked to review soon. Entry details always show it. */
  getListReviewMarksEnabled(): boolean {
    return Number((this.db.prepare("SELECT list_review_marks_enabled FROM app_settings WHERE singleton_id = 1").get() as { list_review_marks_enabled: number }).list_review_marks_enabled) === 1;
  }
  setListReviewMarksEnabled(enabled: boolean): boolean {
    this.db.prepare("UPDATE app_settings SET list_review_marks_enabled = ? WHERE singleton_id = 1").run(enabled ? 1 : 0);
    return enabled;
  }
  /** Whether the practice profile shows the chart of coming reviews. Without it, the calendar is longer. */
  getProfileChartEnabled(): boolean {
    return Number((this.db.prepare("SELECT profile_chart_enabled FROM app_settings WHERE singleton_id = 1").get() as { profile_chart_enabled: number }).profile_chart_enabled) === 1;
  }
  setProfileChartEnabled(enabled: boolean): boolean {
    this.db.prepare("UPDATE app_settings SET profile_chart_enabled = ? WHERE singleton_id = 1").run(enabled ? 1 : 0);
    return enabled;
  }
  getTtsSettings(): TtsSettings {
    const row = this.db.prepare("SELECT tts_enabled, tts_provider_id FROM app_settings WHERE singleton_id = 1")
      .get() as { tts_enabled: number; tts_provider_id: string };
    return { enabled: row.tts_enabled === 1, providerId: row.tts_provider_id };
  }
  setWorkbookImportFilePath(workbookId: number, path: string | null): WorkbookRow {
    this.requireWorkbook(workbookId);
    const trimmed = trimOptional(path);
    const normalized = trimmed ? resolve(trimmed) : null;
    this.db.prepare("UPDATE workbooks SET import_file_path = ?, updated_at = ? WHERE id = ?").run(normalized, new Date().toISOString(), workbookId);
    return this.requireWorkbook(workbookId);
  }

  setWorkbookDailyGoal(workbookId: number, goal: number | null): WorkbookRow {
    this.requireWorkbook(workbookId);
    assertDailyGoal(goal);
    transaction(this.db, () => this.writeSetWorkbookDailyGoal(workbookId, goal));
    return this.requireWorkbook(workbookId);
  }

  private writeSetWorkbookDailyGoal(workbookId: number, goal: number | null): void {
    this.db.prepare("UPDATE workbooks SET daily_goal = ?, updated_at = ? WHERE id = ?")
      .run(goal, new Date().toISOString(), workbookId);
    this.db.prepare("UPDATE workbook_daily_practice SET goal_snapshot = ? WHERE workbook_id = ? AND practice_day = ?")
      .run(goal, workbookId, localCalendarDay());
  }

  /** Also reschedules, from their last test, the words whose wait depends on this setting. */
  private writeSetLongerWaits(workbookId: number, longerWaits: boolean): void {
    this.db.prepare("UPDATE workbooks SET longer_waits = ?, updated_at = ? WHERE id = ?").run(longerWaits ? 1 : 0, new Date().toISOString(), workbookId);
    const workbook = this.requireWorkbook(workbookId);
    const rows = this.db.prepare(`SELECT s.entry_id FROM entry_stats s JOIN entries e ON e.id = s.entry_id
      WHERE e.workbook_id = ? AND s.last_tested IS NOT NULL AND s.error_count = 0 AND s.is_starred = 0 AND s.review_soon = 0 AND s.correct_streak >= ?`)
      .all(workbookId, LIKELY_KNOWN_STREAK) as Array<{ entry_id: number }>;
    const reschedule = this.db.prepare("UPDATE entry_stats SET next_test_deadline = ? WHERE entry_id = ?");
    for (const { entry_id: entryId } of rows) {
      const entry = this.requireEntry(entryId);
      reschedule.run(reviewDeadline(entry.lastTested!, 0, this.correctDays(workbook, entry)), entryId);
    }
  }

  updateWorkbookSettingsSections(workbookId: number, changes: WorkbookSettingsChanges, confirmDataLoss = false): WorkbookRow {
    this.requireWorkbook(workbookId);
    const tts = changes.tts && { ...changes.tts, providerId: trimRequired(changes.tts.providerId, "TTS provider ID") };
    if (tts?.providerId === "null") throw new ValidationError("TTS provider ID must identify an engine.");
    const name = changes.name === undefined ? undefined : trimRequired(changes.name, "Workbook name");
    assertDailyGoal(changes.dailyGoal ?? null);
    if (changes.test && !TEST_MODES.includes(changes.test.mode)) throw new ValidationError("The test mode must be Learn, Review, or Auto.");
    if (changes.test && (!changes.test.types.length || changes.test.types.some((type) => !TEST_TYPES.includes(type)))) throw new ValidationError("At least one test type must be on.");
    if (changes.test && (!Number.isSafeInteger(changes.test.words) || changes.test.words <= 0)) throw new ValidationError("Words per test must be a positive whole number.");
    transaction(this.db, () => {
      if (name !== undefined) this.db.prepare("UPDATE workbooks SET name = ?, updated_at = ? WHERE id = ?").run(name, new Date().toISOString(), workbookId);
      if (changes.attributes) this.writeUpdateWorkbookAttributes(workbookId, changes.attributes, confirmDataLoss);
      if (changes.tags) this.writeUpdateWorkbookTags(workbookId, changes.tags, confirmDataLoss);
      if (changes.importFilePath !== undefined) this.setWorkbookImportFilePath(workbookId, changes.importFilePath);
      if (changes.importDefaults) {
        this.db.prepare("UPDATE workbooks SET import_source = ?, import_preserve_test_data = ?, updated_at = ? WHERE id = ?")
          .run(changes.importDefaults.source, changes.importDefaults.preserveTestData ? 1 : 0, new Date().toISOString(), workbookId);
      }
      if (changes.dailyGoal !== undefined) this.writeSetWorkbookDailyGoal(workbookId, changes.dailyGoal);
      if (changes.test) {
        this.db.prepare("UPDATE workbooks SET test_mode = ?, test_types = ?, test_words = ?, updated_at = ? WHERE id = ?")
          .run(changes.test.mode, TEST_TYPES.filter((type) => changes.test!.types.includes(type)).join(","), changes.test.words, new Date().toISOString(), workbookId);
      }
      if (changes.longerWaits !== undefined) this.writeSetLongerWaits(workbookId, changes.longerWaits);
      if (changes.appearance) {
        this.setTierColorsEnabled(changes.appearance.tierColors);
        this.setTierSelectionEnabled(changes.appearance.tierSelection);
        this.setListStarsEnabled(changes.appearance.listStars);
        this.setListReviewMarksEnabled(changes.appearance.listReviewMarks);
        this.setWorkbookProgressEnabled(changes.appearance.homepageProgress);
      }
      if (tts) {
        this.db.prepare("UPDATE app_settings SET tts_enabled = ?, tts_provider_id = ? WHERE singleton_id = 1")
          .run(tts.enabled ? 1 : 0, tts.providerId);
      }
    });
    return this.requireWorkbook(workbookId);
  }

  listDailyPractice(workbookId: number): DailyPracticeRow[] {
    this.requireWorkbook(workbookId);
    const rows = this.db.prepare("SELECT practice_day, practice_count, goal_snapshot FROM workbook_daily_practice WHERE workbook_id = ? ORDER BY practice_day")
      .all(workbookId) as Array<{ practice_day: string; practice_count: number; goal_snapshot: number | null }>;
    return rows.map((row) => ({ day: row.practice_day, practiceCount: Number(row.practice_count), goalSnapshot: row.goal_snapshot == null ? null : Number(row.goal_snapshot) }));
  }

  /** How many words come due on each of the `days` days after `today`. Words that are due already are not in it. */
  listComingReviews(workbookId: number, today: string, days: number): number[] {
    this.requireWorkbook(workbookId);
    const rows = this.db.prepare(`SELECT ${DEADLINE_DAY_SQL} AS day, COUNT(*) AS words FROM entries e JOIN entry_stats s ON s.entry_id = e.id
      WHERE e.workbook_id = ? AND s.last_tested IS NOT NULL AND ${DEADLINE_DAY_SQL} BETWEEN ? AND ? GROUP BY day`)
      .all(workbookId, addCalendarDays(today, 1), addCalendarDays(today, days)) as Array<{ day: string; words: number }>;
    const words = new Map(rows.map((row) => [row.day, Number(row.words)]));
    return Array.from({ length: days }, (_, index) => words.get(addCalendarDays(today, index + 1)) ?? 0);
  }

  getEntry(entryId: number): EntryRow | null { return this.readEntries("e.id = ?", entryId)[0] ?? null; }
  /** Reads the matching entries of one workbook with one query for each kind of data, since a list can have thousands of them. */
  private readEntries(condition: "e.id = ?" | "e.workbook_id = ?", id: number, orderBy = "e.id"): EntryRow[] {
    const rows = this.db.prepare(`SELECT e.*, s.test_count, s.error_count, s.last_tested, s.next_test_deadline, s.is_starred, s.review_soon, s.correct_streak
      FROM entries e JOIN entry_stats s ON s.entry_id = e.id WHERE ${condition} ORDER BY ${orderBy}`).all(id) as Record<string, unknown>[];
    if (!rows.length) return [];
    const workbookId = Number(rows[0].workbook_id);
    const fields = (this.db.prepare("SELECT id, field_key, role, preset_key FROM workbook_fields WHERE workbook_id = ? ORDER BY role, position").all(workbookId) as Record<string, unknown>[])
      .map((field) => ({ id: Number(field.id), key: String(field.field_key), role: field.role, presetKey: field.preset_key }));
    const meaningFields = fields.filter((field) => field.role === "meaning");
    const optionalFields = fields.filter((field) => field.role === "optional");
    const kanaField = fields.find((field) => field.presetKey === "kana");
    const values = new Map<number, Map<number, string>>();
    for (const row of this.db.prepare(`SELECT v.entry_id, v.field_id, v.value FROM entry_field_values v JOIN entries e ON e.id = v.entry_id WHERE ${condition}`).all(id) as Record<string, unknown>[]) {
      const entryId = Number(row.entry_id);
      if (!values.has(entryId)) values.set(entryId, new Map());
      values.get(entryId)!.set(Number(row.field_id), String(row.value));
    }
    const tags = new Map<number, Tag[]>();
    for (const row of this.db.prepare(`SELECT et.entry_id, t.id, t.tag_type_id, t.name FROM entry_tags et JOIN entries e ON e.id = et.entry_id
      JOIN tags t ON t.id = et.tag_id JOIN tag_types tt ON tt.id = t.tag_type_id
      WHERE ${condition} ORDER BY tt.position, t.name`).all(id) as Record<string, unknown>[]) {
      const entryId = Number(row.entry_id);
      if (!tags.has(entryId)) tags.set(entryId, []);
      tags.get(entryId)!.push({ id: Number(row.id), tagTypeId: Number(row.tag_type_id), name: String(row.name) });
    }
    return rows.map((row) => {
      const entryId = Number(row.id);
      const value = (field: { id: number }) => values.get(entryId)?.get(field.id) ?? "";
      const meanings = meaningFields.map(value);
      const testCount = Number(row.test_count); const errorCount = Number(row.error_count);
      return {
        id: entryId, workbookId, vocabulary: String(row.vocabulary), meaning: meanings[0] ?? "", meanings,
        kanaText: (kanaField && value(kanaField)) || null, attributes: Object.fromEntries(optionalFields.map((field) => [field.key, value(field)])),
        tags: tags.get(entryId) ?? [],
        createdAt: String(row.created_at), updatedAt: String(row.updated_at), testCount, errorCount, tier: tierFor(testCount, errorCount), correctStreak: knownStreak(Number(row.correct_streak), testCount, errorCount), starred: Number(row.is_starred) === 1, reviewSoon: Number(row.review_soon) === 1,
        lastTested: row.last_tested == null ? null : String(row.last_tested), nextTestDeadline: row.next_test_deadline == null ? null : String(row.next_test_deadline),
      };
    });
  }

  addEntry(workbookId: number, vocabulary: string, meaning: string, meanings?: string[], attributes: Record<string, string> = {}, tagIds: number[] = []): EntryRow {
    const workbook = this.requireWorkbook(workbookId);
    const values = this.normalizeEntryMeanings(workbook, meanings?.length ? meanings : [meaning]);
    this.validateEntryAssociations(workbookId, attributes, tagIds);
    attributes = preserveInactiveAttributes(workbook, attributes);
    const now = new Date().toISOString();
    const id = transaction(this.db, () => {
      const result = this.db.prepare("INSERT INTO entries (workbook_id, vocabulary, created_at, updated_at) VALUES (?, ?, ?, ?)").run(workbookId, trimRequired(vocabulary, "Vocabulary"), now, now);
      const entryId = Number(result.lastInsertRowid);
      this.saveEntryValues(entryId, workbookId, values, attributes); this.saveEntryTags(entryId, workbookId, tagIds);
      this.db.prepare("INSERT INTO entry_stats (entry_id) VALUES (?)").run(entryId);
      return entryId;
    });
    return this.getEntry(id)!;
  }
  importEntries(workbookId: number, entries: ImportEntryInput[], options: ImportOptions = {}): ImportResult {
    const workbook = this.requireWorkbook(workbookId);
    for (const entry of entries) {
      trimRequired(entry.vocabulary, "Vocabulary");
      this.validateEntryAssociations(workbookId, entry.attributes, entry.tagIds);
    }
    return transaction(this.db, () => {
      const existing = this.listEntries(workbookId);
      const updatedTimes = new Map(existing.map((entry) => [entry.id, Date.parse(entry.updatedAt)]));
      const counts = { new: 0, changed: 0, unchanged: 0 };
      const touched = new Set<number>();
      for (const { status, target, after } of planImport(workbook, existing, entries, options.leftOut)) {
        counts[status]++;
        if (target.id === null) {
          const now = new Date().toISOString();
          const id = Number(this.db.prepare("INSERT INTO entries (workbook_id, vocabulary, created_at, updated_at) VALUES (?, ?, ?, ?)").run(workbookId, after.vocabulary, now, now).lastInsertRowid);
          target.id = id; // Later records for the same word share this target.
          updatedTimes.set(id, Date.parse(now));
          this.saveEntryValues(id, workbookId, after.meanings, after.attributes); this.saveEntryTags(id, workbookId, after.tagIds);
          this.db.prepare("INSERT INTO entry_stats (entry_id) VALUES (?)").run(id);
        } else if (status === "changed") {
          const id = target.id;
          this.db.prepare("DELETE FROM entry_field_values WHERE entry_id = ?").run(id);
          this.saveEntryValues(id, workbookId, after.meanings, after.attributes); this.saveEntryTags(id, workbookId, after.tagIds);
          const previousTime = updatedTimes.get(id) ?? NaN;
          const updatedTime = Math.max(Date.now(), Number.isNaN(previousTime) ? 0 : previousTime + 1);
          updatedTimes.set(id, updatedTime);
          this.db.prepare("UPDATE entries SET updated_at = ? WHERE id = ?").run(new Date(updatedTime).toISOString(), id);
          if (!options.preserveTestData) this.resetEntryStats(id);
        }
        touched.add(target.id);
      }
      return { added: counts.new, updated: counts.changed, unchanged: counts.unchanged, entries: [...touched].map((id) => this.getEntry(id)!) };
    });
  }
  updateEntry(entryId: number, vocabulary: string, meaning: string, meanings?: string[], attributes: Record<string, string> = {}, tagIds: number[] = [], options: EntryUpdateOptions = {}): EntryRow {
    const existing = this.requireEntry(entryId); const workbook = this.requireWorkbook(existing.workbookId);
    const values = this.normalizeEntryMeanings(workbook, meanings?.length ? meanings : [meaning]);
    this.validateEntryAssociations(existing.workbookId, attributes, tagIds);
    attributes = preserveInactiveAttributes(workbook, attributes, existing);
    const normalizedVocabulary = trimRequired(vocabulary, "Vocabulary");
    if (entryContentMatches(existing, { vocabulary: normalizedVocabulary, meanings: values, attributes, tagIds })) return existing;
    transaction(this.db, () => {
      this.db.prepare("UPDATE entries SET vocabulary = ?, updated_at = ? WHERE id = ?").run(normalizedVocabulary, new Date().toISOString(), entryId);
      this.db.prepare("DELETE FROM entry_field_values WHERE entry_id = ?").run(entryId);
      this.saveEntryValues(entryId, existing.workbookId, values, attributes); this.saveEntryTags(entryId, existing.workbookId, tagIds);
      if (!options.preserveTestData) this.resetEntryStats(entryId);
    });
    return this.getEntry(entryId)!;
  }
  deleteEntry(entryId: number): void { this.requireEntry(entryId); this.db.prepare("DELETE FROM entries WHERE id = ?").run(entryId); }

  listMetadataAttributes(workbookId: number): MetadataAttribute[] { return this.requireWorkbook(workbookId).metadataAttributes; }
  getMeaningPromotionImpact(workbookId: number, fieldId: number): MeaningPromotionImpact {
    const field = this.db.prepare("SELECT role FROM workbook_fields WHERE id = ? AND workbook_id = ?").get(fieldId, workbookId) as { role: string } | undefined;
    if (!field || field.role !== "meaning") throw new ValidationError(`Meaning attribute ${fieldId} does not belong to this workbook.`);
    const row = this.db.prepare(`SELECT COUNT(*) AS count FROM entries e
      LEFT JOIN entry_field_values v ON v.entry_id = e.id AND v.field_id = ?
      WHERE e.workbook_id = ? AND trim(COALESCE(v.value, '')) = ''`).get(fieldId, workbookId) as { count: number };
    return { emptyEntryCount: Number(row.count) };
  }
  previewWorkbookAttributesUpdate(workbookId: number, draft: WorkbookAttributesDraft): WorkbookUpdateImpact {
    this.requireWorkbook(workbookId);
    const normalized = this.normalizeAttributesDraft(workbookId, draft);
    const retainedIds = new Set(normalized.fields.flatMap((field) => field.id === undefined ? [] : [field.id]));
    const rows = this.db.prepare(`SELECT f.id, f.field_key, f.label, COUNT(CASE WHEN trim(v.value) <> '' THEN 1 END) AS value_count
      FROM workbook_fields f LEFT JOIN entry_field_values v ON v.field_id = f.id
      WHERE f.workbook_id = ? GROUP BY f.id ORDER BY f.role, f.position`).all(workbookId) as Record<string, unknown>[];
    return { populatedFields: rows.filter((row) => !retainedIds.has(Number(row.id)) && Number(row.value_count) > 0)
      .map((row) => ({ key: String(row.field_key), label: String(row.label), valueCount: Number(row.value_count) })) };
  }
  updateWorkbookAttributes(workbookId: number, draft: WorkbookAttributesDraft, confirmDataLoss = false): WorkbookRow {
    transaction(this.db, () => this.writeUpdateWorkbookAttributes(workbookId, draft, confirmDataLoss));
    return this.requireWorkbook(workbookId);
  }

  private writeUpdateWorkbookAttributes(workbookId: number, draft: WorkbookAttributesDraft, confirmDataLoss: boolean): void {
    const normalized = this.normalizeAttributesDraft(workbookId, draft);
    this.assertPrimaryMeaningSaved(workbookId, normalized);
    const impact = this.previewWorkbookAttributesUpdate(workbookId, normalized);
    if (impact.populatedFields.length > 0 && !confirmDataLoss) throw new WorkbookDataLossError(impact);
    const retainedIds = new Set(normalized.fields.flatMap((field) => field.id === undefined ? [] : [field.id]));
    const existing = this.db.prepare("SELECT id FROM workbook_fields WHERE workbook_id = ?").all(workbookId) as Array<{ id: number }>;
    for (const row of existing) if (!retainedIds.has(Number(row.id))) this.db.prepare("DELETE FROM workbook_fields WHERE id = ? AND workbook_id = ?").run(row.id, workbookId);
    const maxPosition = Number((this.db.prepare("SELECT COALESCE(MAX(position), 0) AS value FROM workbook_fields WHERE workbook_id = ?").get(workbookId) as { value: number }).value);
    this.db.prepare("UPDATE workbook_fields SET position = position + ? WHERE workbook_id = ?").run(maxPosition + 100, workbookId);
    const update = this.db.prepare("UPDATE workbook_fields SET position=?, label=?, language_code=?, is_required=?, is_visible=?, is_active=? WHERE id=? AND workbook_id=?");
    const insert = this.db.prepare("INSERT INTO workbook_fields (workbook_id,field_key,role,position,label,language_code,is_required,is_visible,provenance,preset_key,is_active) VALUES (?,?,?,?,?,?,?,?,'custom',NULL,1)");
    for (const field of normalized.fields) {
      if (field.id !== undefined) update.run(field.displayOrder, field.label, field.languageCode, field.required ? 1 : 0, field.visible ? 1 : 0, isActiveAttribute(field) ? 1 : 0, field.id, workbookId);
      else {
        if (field.role === undefined) throw new Error("Normalized workbook fields must have a role.");
        const result = insert.run(workbookId, field.key, field.role, field.displayOrder, field.label, field.languageCode, field.required ? 1 : 0, field.visible ? 1 : 0);
        const fieldId = Number(result.lastInsertRowid);
        this.db.prepare("INSERT INTO entry_field_values (entry_id,field_id,workbook_id,value) SELECT id,?,?,'' FROM entries WHERE workbook_id=?").run(fieldId, workbookId, workbookId);
      }
    }
    this.db.prepare("UPDATE workbooks SET vocabulary_label=?, updated_at=? WHERE id=?").run(normalized.vocabularyLabel, new Date().toISOString(), workbookId);
  }

  listTagTypes(workbookId: number): TagType[] {
    this.requireWorkbook(workbookId);
    const types = this.db.prepare("SELECT id, name, position, is_visible FROM tag_types WHERE workbook_id = ? ORDER BY position").all(workbookId) as Record<string, unknown>[];
    const tags = this.db.prepare("SELECT id, tag_type_id, name FROM tags WHERE workbook_id = ? ORDER BY name").all(workbookId) as Record<string, unknown>[];
    return types.map((type) => ({
      id: Number(type.id), workbookId, name: String(type.name), position: Number(type.position), visible: Number(type.is_visible) === 1,
      tags: tags.filter((tag) => Number(tag.tag_type_id) === Number(type.id)).map((tag) => ({ id: Number(tag.id), tagTypeId: Number(type.id), name: String(tag.name) })),
    }));
  }
  previewWorkbookTagsUpdate(workbookId: number, draft: WorkbookTagsDraft): TagUpdateImpact {
    const normalized = this.normalizeTagsDraft(workbookId, draft);
    const retainedTypeIds = new Set(normalized.types.flatMap((type) => type.id === undefined ? [] : [type.id]));
    const retainedTagIds = new Set(normalized.types.flatMap((type) => type.tags.flatMap((tag) => tag.id === undefined ? [] : [tag.id])));
    const existingTypes = this.listTagTypes(workbookId);
    const assignmentRows = this.db.prepare(`SELECT t.id, COUNT(et.entry_id) AS assignment_count, COUNT(DISTINCT et.entry_id) AS entry_count
      FROM tags t LEFT JOIN entry_tags et ON et.tag_id = t.id WHERE t.workbook_id = ? GROUP BY t.id`).all(workbookId) as Array<{ id: number; assignment_count: number; entry_count: number }>;
    const assignments = new Map(assignmentRows.map((row) => [Number(row.id), { assignmentCount: Number(row.assignment_count), entryCount: Number(row.entry_count) }]));
    const removals: TagUpdateImpact["removals"] = [];
    for (const type of existingTypes) {
      if (!retainedTypeIds.has(type.id)) {
        const assignmentCount = type.tags.reduce((sum, tag) => sum + (assignments.get(tag.id)?.assignmentCount ?? 0), 0);
        const entryRow = this.db.prepare(`SELECT COUNT(DISTINCT et.entry_id) AS count FROM entry_tags et JOIN tags t ON t.id = et.tag_id
          WHERE t.tag_type_id = ?`).get(type.id) as { count: number };
        if (assignmentCount > 0) removals.push({ typeName: type.name, tagName: null, tagCount: type.tags.length, assignmentCount, entryCount: Number(entryRow.count) });
        continue;
      }
      for (const tag of type.tags) {
        if (retainedTagIds.has(tag.id)) continue;
        const counts = assignments.get(tag.id) ?? { assignmentCount: 0, entryCount: 0 };
        if (counts.assignmentCount > 0) removals.push({ typeName: type.name, tagName: tag.name, tagCount: 1, ...counts });
      }
    }
    return { removals };
  }
  updateWorkbookTags(workbookId: number, draft: WorkbookTagsDraft, confirmDataLoss = false): TagType[] {
    transaction(this.db, () => this.writeUpdateWorkbookTags(workbookId, draft, confirmDataLoss));
    return this.listTagTypes(workbookId);
  }

  private writeUpdateWorkbookTags(workbookId: number, draft: WorkbookTagsDraft, confirmDataLoss: boolean): void {
    const normalized = this.normalizeTagsDraft(workbookId, draft);
    const impact = this.previewWorkbookTagsUpdate(workbookId, normalized);
    if (impact.removals.length > 0 && !confirmDataLoss) throw new TagDataLossError(impact);
    const retainedTypeIds = new Set(normalized.types.flatMap((type) => type.id === undefined ? [] : [type.id]));
    const retainedTagIds = new Set(normalized.types.flatMap((type) => type.tags.flatMap((tag) => tag.id === undefined ? [] : [tag.id])));
    for (const row of this.db.prepare("SELECT id FROM tag_types WHERE workbook_id = ?").all(workbookId) as Array<{ id: number }>) {
      if (!retainedTypeIds.has(Number(row.id))) this.db.prepare("DELETE FROM tag_types WHERE id = ? AND workbook_id = ?").run(row.id, workbookId);
    }
    for (const row of this.db.prepare("SELECT id FROM tags WHERE workbook_id = ?").all(workbookId) as Array<{ id: number }>) {
      if (!retainedTagIds.has(Number(row.id))) this.db.prepare("DELETE FROM tags WHERE id = ? AND workbook_id = ?").run(row.id, workbookId);
    }
    // Move retained names out of their UNIQUE namespaces so swaps remain atomic.
    for (const typeId of retainedTypeIds) {
      const result = this.db.prepare("UPDATE tag_types SET name = ? WHERE id = ? AND workbook_id = ?").run(`__vocabhelper_stage_${Date.now()}_${Math.random()}_${typeId}__`, typeId, workbookId);
      if (Number(result.changes) !== 1) throw new ValidationError("A tag type changed while it was being saved.");
    }
    for (const tagId of retainedTagIds) {
      const result = this.db.prepare("UPDATE tags SET name = ? WHERE id = ? AND workbook_id = ?").run(`__vocabhelper_stage_${Date.now()}_${Math.random()}_${tagId}__`, tagId, workbookId);
      if (Number(result.changes) !== 1) throw new ValidationError("A tag changed while it was being saved.");
    }
    const offset = Number((this.db.prepare("SELECT COALESCE(MAX(position), 0) AS value FROM tag_types WHERE workbook_id = ?").get(workbookId) as { value: number }).value) + 100;
    this.db.prepare("UPDATE tag_types SET position = position + ? WHERE workbook_id = ?").run(offset, workbookId);
    for (const [index, type] of normalized.types.entries()) {
      let typeId = type.id;
      if (typeId === undefined) typeId = Number(this.db.prepare("INSERT INTO tag_types (workbook_id, name, position, is_visible) VALUES (?, ?, ?, ?)").run(workbookId, type.name, index + 1, type.visible ? 1 : 0).lastInsertRowid);
      else {
        const result = this.db.prepare("UPDATE tag_types SET name = ?, position = ?, is_visible = ? WHERE id = ? AND workbook_id = ?").run(type.name, index + 1, type.visible ? 1 : 0, typeId, workbookId);
        if (Number(result.changes) !== 1) throw new ValidationError("A tag type changed while it was being saved.");
      }
      for (const tag of type.tags) {
        if (tag.id === undefined) this.db.prepare("INSERT INTO tags (tag_type_id, workbook_id, name) VALUES (?, ?, ?)").run(typeId, workbookId, tag.name);
        else {
          const result = this.db.prepare("UPDATE tags SET name = ? WHERE id = ? AND tag_type_id = ? AND workbook_id = ?").run(tag.name, tag.id, typeId, workbookId);
          if (Number(result.changes) !== 1) throw new ValidationError("A tag changed while it was being saved.");
        }
      }
    }
  }

  getEntryStats(entryId: number) {
    const entry = this.requireEntry(entryId);
    return { testCount: entry.testCount, errorCount: entry.errorCount, tier: entry.tier, lastTested: entry.lastTested, nextTestDeadline: entry.nextTestDeadline };
  }
  completePracticeSession(workbookId: number, results: PracticeSessionResult[], completedDay: string): EntryRow[] {
    const workbook = this.requireWorkbook(workbookId);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(completedDay) ||
        Number.isNaN(Date.parse(completedDay)) || addCalendarDays(completedDay, 0) !== completedDay) {
      throw new ValidationError("A valid completion day is required.");
    }
    return transaction(this.db, () => {
      const seen = new Set<number>();
      for (const result of results) {
        const entry = this.requireEntry(result.entryId);
        if (entry.workbookId !== workbookId || seen.has(entry.id)) throw new ValidationError("Session entries must be unique and belong to this workbook.");
        if (!result.answers.length || result.answers.some((answer) => typeof answer !== "boolean") ||
            result.answers.at(-1) !== true || result.answers.slice(0, -1).some(Boolean)) {
          throw new ValidationError("Every session entry must finish with its first correct answer.");
        }
        seen.add(entry.id);
        let errors = entry.errorCount;
        for (const [index, correct] of result.answers.entries()) {
          errors = correct ? Math.max(0, errors - (index === 0 ? 1 : 0)) : Math.min(3, errors + 1);
        }
        const starred = (result.starred ?? entry.starred) && errors === 0;
        const reviewSoon = result.reviewSoon === true && !starred;
        const correctStreak = nextStreak(entry, result.answers[0], reviewSoon);
        this.db.prepare("INSERT INTO entry_test_history (entry_id, test_type, practice_day, wrong_answers) VALUES (?, ?, ?, ?)")
          .run(entry.id, result.type ?? "meaning", completedDay, result.answers.length - 1);
        const deadline = reviewSoon ? addCalendarDays(completedDay, REVIEW_SOON_DAYS)
          : reviewDeadline(completedDay, errors, this.correctDays(workbook, { ...entry, starred, correctStreak }));
        this.db.prepare(`UPDATE entry_stats SET test_count = test_count + ?, error_count = ?, last_tested = ?, next_test_deadline = ?,
          is_starred = ?, review_soon = ?, correct_streak = ? WHERE entry_id = ?`)
          .run(result.answers.length, errors, completedDay, deadline, starred ? 1 : 0, reviewSoon ? 1 : 0, correctStreak, entry.id);
      }
      if (results.length > 0) {
        this.db.prepare(`INSERT INTO workbook_daily_practice (workbook_id, practice_day, practice_count, goal_snapshot) VALUES (?, ?, ?, ?)
          ON CONFLICT (workbook_id, practice_day) DO UPDATE SET practice_count = practice_count + excluded.practice_count`)
          .run(workbookId, completedDay, results.length, workbook.dailyGoal);
      }
      return results.map((result) => this.requireEntry(result.entryId));
    });
  }
  /** How often the word was asked in each type, and how the last one went, beginning with the type that it has gone longest without. */
  private typeHistory(entryId: number): TypeHistory[] {
    // With one MAX in the query, SQLite takes the other columns from the row that has it.
    const rows = this.db.prepare(`SELECT test_type, COUNT(*) AS tests, wrong_answers, MAX(id) AS last_id FROM entry_test_history
      WHERE entry_id = ? GROUP BY test_type ORDER BY last_id`).all(entryId) as Array<{ test_type: string; tests: number; wrong_answers: number }>;
    return rows.map((row) => ({ type: row.test_type as TestType, tests: Number(row.tests), right: Number(row.wrong_answers) === 0 }));
  }
  /** The last result of each type that this word's tests can use. */
  listTypeResults(entryId: number): TypeResult[] {
    const entry = this.requireEntry(entryId);
    return typeResults(this.requireWorkbook(entry.workbookId), entry, this.typeHistory(entryId));
  }
  /** How the types of questions went from one day to another, for those that were asked. */
  listTypeScores(workbookId: number, from: string, to: string): TypeScore[] {
    const rows = this.db.prepare(`SELECT h.test_type, COUNT(*) AS total, SUM(h.wrong_answers = 0) AS right_total FROM entry_test_history h JOIN entries e ON e.id = h.entry_id
      WHERE e.workbook_id = ? AND h.practice_day BETWEEN ? AND ? GROUP BY h.test_type`).all(workbookId, from, to) as Array<{ test_type: string; total: number; right_total: number }>;
    return TEST_TYPES.flatMap((type) => rows.filter((row) => row.test_type === type).map((row) => ({ type, right: Number(row.right_total), total: Number(row.total) })));
  }
  /** Days until the next test of a word without errors. */
  private correctDays(workbook: WorkbookRow, entry: EntryRow): number {
    return correctReviewDays({ ...entry, longerWaits: workbook.longerWaits });
  }
  /** Adds or removes the star of a tested, error-free entry and reschedules it from its last test. A new star replaces the review-soon mark. */
  setStarred(entryId: number, starred: boolean): EntryRow {
    const entry = this.requireEntry(entryId);
    if (!entry.lastTested || entry.tier !== "green") {
      throw new ValidationError("Only tested words with no errors can be starred.");
    }
    if (entry.starred === starred) return entry;
    this.db.prepare("UPDATE entry_stats SET is_starred = ?, review_soon = 0, next_test_deadline = ? WHERE entry_id = ?")
      .run(starred ? 1 : 0, reviewDeadline(entry.lastTested, 0, this.correctDays(this.requireWorkbook(entry.workbookId), { ...entry, starred })), entryId);
    return this.requireEntry(entryId);
  }
  /**
   * Marks a tested entry to be tested first from REVIEW_SOON_DAYS on, or removes the mark and restores the normal deadline.
   * A new entry has no deadline: its mark puts it before the other new ones.
   */
  setReviewSoon(entryId: number, reviewSoon: boolean): EntryRow {
    const entry = this.requireEntry(entryId);
    if (entry.starred) throw new ValidationError("Remove the star before marking this word.");
    if (entry.reviewSoon === reviewSoon) return entry;
    const deadline = !entry.lastTested ? null : reviewSoon ? addCalendarDays(localCalendarDay(), REVIEW_SOON_DAYS) : reviewDeadline(entry.lastTested, entry.errorCount, this.correctDays(this.requireWorkbook(entry.workbookId), entry));
    this.db.prepare("UPDATE entry_stats SET review_soon = ?, next_test_deadline = ? WHERE entry_id = ?").run(reviewSoon ? 1 : 0, deadline, entryId);
    return this.requireEntry(entryId);
  }
  increasePriority(entryId: number): EntryRow { return this.adjustPriority(entryId, true); }
  decreasePriority(entryId: number): EntryRow { return this.adjustPriority(entryId, false); }
  /**
   * A workbook's words in the order in which tests take them: new ones, with marked ones first and otherwise as they were added, then marked entries whose day has come,
   * due, future, future starred, and marked entries that must still wait. Equally urgent ones come in random order.
   */
  listPracticeOrder(workbookId: number): PracticeWord[] {
    this.requireWorkbook(workbookId);
    const today = localCalendarDay();
    const rows = this.db.prepare(`SELECT e.id, s.last_tested IS NULL AS is_new FROM entries e JOIN entry_stats s ON s.entry_id = e.id WHERE e.workbook_id = ?
      ORDER BY CASE WHEN s.last_tested IS NULL THEN 1 - s.review_soon
        WHEN s.review_soon = 1 THEN CASE WHEN s.next_test_deadline <= ? THEN 2 ELSE 6 END
        WHEN ${DEADLINE_DAY_SQL} <= ? THEN 3 WHEN s.is_starred = 0 THEN 4 ELSE 5 END,
      CASE WHEN s.last_tested IS NULL THEN e.id END, CASE WHEN s.review_soon = 1 THEN s.next_test_deadline END, s.error_count DESC, RANDOM()`).all(workbookId, today, today) as Array<{ id: number; is_new: number }>;
    return rows.map((row) => ({ id: Number(row.id), isNew: Boolean(row.is_new), draw: Math.random() }));
  }
  /** How many words of a workbook had their first test today. */
  countLearnedToday(workbookId: number): number {
    const row = this.db.prepare(`SELECT COUNT(*) AS learned FROM (SELECT h.entry_id FROM entry_test_history h JOIN entries e ON e.id = h.entry_id
      WHERE e.workbook_id = ? GROUP BY h.entry_id HAVING MIN(h.practice_day) = ?)`).get(workbookId, localCalendarDay()) as { learned: number };
    return Number(row.learned);
  }
  /** One question for each of these words, in random order. */
  listPracticeQuestions(workbookId: number, words: PracticeWord[], types: TestType[]): Question[] {
    const workbook = this.requireWorkbook(workbookId);
    return planQuestions(workbook, shuffled(words).map(({ id, draw }) => ({ entry: this.requireEntry(id), draw, history: this.typeHistory(id) })), types);
  }
  /** The questions of a test with these settings. */
  selectPracticeQuestions(workbookId: number, { mode, types, words }: TestSettings): Question[] {
    const newLeft = newWordsLeft(this.requireWorkbook(workbookId).dailyGoal, this.countLearnedToday(workbookId));
    return this.listPracticeQuestions(workbookId, wordsForMode(this.listPracticeOrder(workbookId), mode, newLeft).slice(0, words), types);
  }

  private adjustPriority(entryId: number, increase: boolean): EntryRow {
    const entry = this.requireEntry(entryId);
    if (entry.testCount === 0) throw new ValidationError("Untested entries cannot have their priority adjusted.");
    const next = increase ? (entry.errorCount === 0 ? 1 : 3) : (entry.errorCount >= 3 ? 2 : 0);
    if (increase && entry.starred) this.setStarred(entryId, false);
    this.db.prepare("UPDATE entry_stats SET error_count = ? WHERE entry_id = ?").run(next, entryId);
    return this.requireEntry(entryId);
  }
  private hydrateWorkbook(row: Record<string, unknown>): WorkbookRow {
    const id = Number(row.id);
    const fields = this.db.prepare("SELECT * FROM workbook_fields WHERE workbook_id = ? ORDER BY role, position").all(id) as Record<string, unknown>[];
    const meanings = fields.filter((field) => field.role === "meaning").map((field) => ({ id: Number(field.id), key: String(field.field_key), position: Number(field.position), visible: Number(field.is_visible) === 1, label: String(field.label), languageCode: field.language_code == null ? null : String(field.language_code) }));
    const vocabularyLabel = String(row.vocabulary_label); const vocabularyLanguageCode = row.vocabulary_language_code == null ? null : String(row.vocabulary_language_code);
    const metadata: MetadataAttribute[] = [
      { key: "vocab", role: "vocabulary", label: vocabularyLabel, languageCode: vocabularyLanguageCode, required: true, visible: true, displayOrder: 0, provenance: "custom" },
      ...fields.map((field) => ({
        id: Number(field.id), key: String(field.field_key), role: String(field.role) as "meaning" | "optional", label: String(field.label), languageCode: field.language_code == null ? null : String(field.language_code),
        required: Number(field.is_required) === 1, visible: Number(field.is_visible) === 1,
        presetKey: field.preset_key == null ? null : String(field.preset_key), active: Number(field.is_active) === 1,
        displayOrder: field.role === "meaning" ? Number(field.position) : meanings.length + Number(field.position), provenance: String(field.provenance) as "preset" | "custom",
      })),
    ];
    return {
      id, name: String(row.name), wordCount: Number(row.word_count ?? 0), createdAt: String(row.created_at), vocabularyLabel, vocabularyLanguageCode,
      vocabularyKind: String(row.vocabulary_kind) as VocabularyKind,
      importFilePath: row.import_file_path == null ? null : String(row.import_file_path),
      importDefaults: { source: row.import_source as ImportSource, preserveTestData: Number(row.import_preserve_test_data) === 1 },
      listOrder: String(row.list_order) as ListOrder,
      dailyGoal: row.daily_goal == null ? null : Number(row.daily_goal), todayPracticeCount: Number(row.today_practice_count ?? 0),
      longerWaits: Number(row.longer_waits) === 1,
      testSettings: { mode: String(row.test_mode) as TestMode, types: String(row.test_types).split(",") as TestType[], words: Number(row.test_words) },
      meaningAttributes: meanings, metadataAttributes: metadata,
    };
  }
  private normalizeConfiguration(input: WorkbookConfigurationInput, workbookId?: number): WorkbookConfigurationInput {
    const kinds: VocabularyKind[] = ["preset_language", "other_language", "non_language"];
    if (!kinds.includes(input.vocabularyKind)) throw new ValidationError("Choose a valid vocabulary type.");
    const code = input.vocabularyKind === "preset_language" ? trimRequired(input.vocabularyLanguageCode ?? "", "Preset language").toUpperCase() : null;
    if (input.vocabularyKind === "preset_language" && !LANGUAGE_PRESET_DEFINITIONS[code!]) throw new ValidationError("Choose a supported language preset.");
    const existingMeanings = workbookId === undefined ? [] : this.requireWorkbook(workbookId).meaningAttributes;
    const meanings = this.normalizeMeaningAttributes(input.meaningAttributes).map((field, index) => {
      const existing = existingMeanings.find((candidate) => field.id === undefined ? candidate.key === (field.key ?? `meaning_${field.position}`) : candidate.id === field.id);
      return { ...field, visible: field.visible ?? existing?.visible ?? index === 0 };
    });
    const keys = new Set<string>();
    const definitions = code ? LANGUAGE_PRESET_DEFINITIONS[code].attributes : [];
    const presetFields = input.presetAttributes;
    if (presetFields.length !== definitions.length || definitions.some((definition) => presetFields.filter((field) => field.presetKey === definition.key).length !== 1)) throw new ValidationError("Language preset attributes cannot be added or removed.");
    if (input.optionalAttributes.some((field) => field.presetKey)) throw new ValidationError("Preset attributes cannot change sections.");
    const supplemental = [...definitions.map((definition) => presetFields.find((field) => field.presetKey === definition.key)!), ...input.optionalAttributes];
    const optional = supplemental.map((field, index) => {
      const key = trimRequired(field.key, "Attribute key").toLowerCase();
      if (key === "vocab" || key.startsWith("meaning_") || keys.has(key)) throw new ValidationError("Optional attribute keys must be unique.");
      keys.add(key);
      return { ...field, key, role: "optional" as const, label: trimRequired(field.label, "Attribute label"), languageCode: field.presetKey ? code : trimOptional(field.languageCode)?.toUpperCase() ?? null, required: false, active: field.presetKey ? field.active !== false : true, displayOrder: index + 1, provenance: field.presetKey ? "preset" as const : "custom" as const };
    });
    this.assertAttributeLabels(optional, "Optional", workbookId);
    const typeNames = new Set<string>();
    const tagTypes = input.tagTypes.map((type) => {
      const name = trimRequired(type.name, "Tag type name"); const typeKey = name.toLocaleLowerCase();
      if (typeNames.has(typeKey)) throw new ValidationError("Tag type names must be unique.");
      typeNames.add(typeKey);
      const tagNames = new Set<string>();
      const tags = type.tags.map((tag) => {
        const tagName = trimRequired(tag.name, "Tag name"); const tagKey = tagName.toLocaleLowerCase();
        if (tagNames.has(tagKey)) throw new ValidationError(`Tag names in ${name} must be unique.`);
        tagNames.add(tagKey); return { ...tag, name: tagName };
      });
      return { ...type, name, visible: Boolean(type.visible), tags };
    });
    return {
      ...input, name: trimRequired(input.name, "Workbook name"), vocabularyLabel: trimRequired(input.vocabularyLabel, "Vocabulary label"), vocabularyLanguageCode: code,
      presetAttributes: optional.filter((field) => Boolean(field.presetKey)),
      meaningAttributes: meanings, optionalAttributes: optional.filter((field) => !field.presetKey), tagTypes,
    };
  }
  private normalizeMeaningAttributes(attributes: MeaningAttribute[]): MeaningAttribute[] {
    if (attributes.length < 1 || attributes.length > 5) throw new ValidationError("Meaning attributes must contain between 1 and 5 items.");
    const fields = attributes.map((field, index) => ({ ...field, position: index + 1, label: trimRequired(field.label, `Meaning ${index + 1} label`), languageCode: trimOptional(field.languageCode)?.toUpperCase() ?? null }));
    if (new Set(fields.map((field) => field.label.toLocaleLowerCase())).size !== fields.length) throw new ValidationError("Meaning attribute labels must be unique.");
    return fields;
  }
  private assertPresetMembership(workbookId: number, fields: MetadataAttribute[]): void {
    const existing = this.requireWorkbook(workbookId).metadataAttributes.filter((field) => field.role !== "vocabulary");
    for (const field of fields) {
      const original = field.id === undefined ? existing.find((candidate) => candidate.key === field.key) : existing.find((candidate) => candidate.id === field.id);
      if ((field.presetKey ?? null) !== (original?.presetKey ?? null)) throw new ValidationError("Language preset identity cannot be changed or assigned to another field.");
      if (field.presetKey && (field.role !== "optional" || field.key !== original?.key)) throw new ValidationError("Language preset attributes cannot change sections or keys.");
    }
    for (const original of existing.filter((field) => field.presetKey)) {
      const matches = fields.filter((field) => field.presetKey === original.presetKey);
      if (matches.length !== 1 || matches[0].key !== original.key || (matches[0].id !== undefined && matches[0].id !== original.id)) throw new ValidationError("Language preset attributes cannot be added or removed.");
    }
  }
  private assertAttributeLabels(fields: MetadataAttribute[], section: string, workbookId?: number): void {
    const originals = workbookId === undefined ? [] : this.requireWorkbook(workbookId).metadataAttributes;
    const labels = fields.map((field) => field.label.trim().toLocaleLowerCase());
    const introducesDuplicate = fields.some((field, index) =>
      labels.indexOf(labels[index]) !== labels.lastIndexOf(labels[index])
      && !originals.some((original) => original.key === field.key && original.label.trim().toLocaleLowerCase() === labels[index]));
    if (introducesDuplicate) throw new ValidationError(`${section} attribute labels must be unique.`);
  }
  private normalizeAttributesDraft(workbookId: number, draft: WorkbookAttributesDraft): WorkbookAttributesDraft {
    const vocabularyLabel = trimRequired(draft.vocabularyLabel, "Vocabulary label");
    this.assertPresetMembership(workbookId, draft.fields);
    const existingRows = this.db.prepare("SELECT id, field_key, role FROM workbook_fields WHERE workbook_id = ?").all(workbookId) as Array<{ id: number; field_key: string; role: "meaning" | "optional" }>;
    const existingById = new Map(existingRows.map((row) => [Number(row.id), row]));
    const existingByKey = new Map(existingRows.map((row) => [String(row.field_key), row]));
    const usedIds = new Set<number>(); const usedKeys = new Set<string>();
    const meanings = draft.fields.filter((field) => field.role === "meaning");
    const presetOrder = this.requireWorkbook(workbookId).metadataAttributes.filter((field) => field.presetKey).map((field) => field.presetKey);
    const optional = [...presetOrder.map((key) => draft.fields.find((field) => field.presetKey === key)!), ...draft.fields.filter((field) => field.role === "optional" && !field.presetKey)];
    if (meanings.length < 1 || meanings.length > 5) throw new ValidationError("Meaning attributes must contain between 1 and 5 items.");
    for (const [section, fields] of [["Meaning", meanings], ["Optional", optional]] as const) {
      for (const field of fields) trimRequired(field.label, `${section} attribute label`);
      this.assertAttributeLabels(fields, section, workbookId);
    }
    const normalizeFields = (fields: MetadataAttribute[], role: "meaning" | "optional") => fields.map((field, index) => {
      const id = field.id;
      if (id !== undefined) {
        const existing = existingById.get(id);
        if (!existing || existing.role !== role || existing.field_key !== field.key) throw new ValidationError(`Attribute '${field.label}' does not belong to this workbook.`);
        if (usedIds.has(id)) throw new ValidationError("Attribute IDs must be unique.");
        usedIds.add(id);
      }
      const key = trimRequired(field.key, "Attribute key");
      if (id === undefined && existingByKey.has(key)) throw new ValidationError(`Attribute key '${key}' already belongs to an existing field.`);
      if (usedKeys.has(key)) throw new ValidationError("Attribute keys must be unique.");
      usedKeys.add(key);
      return { ...field, id, key, role, label: trimRequired(field.label, `${role === "meaning" ? "Meaning" : "Optional"} attribute label`), languageCode: trimOptional(field.languageCode)?.toUpperCase() ?? null,
        required: false, active: isActiveAttribute(field), visible: Boolean(field.visible), displayOrder: index + 1 };
    });
    return { vocabularyLabel, fields: [...normalizeFields(meanings, "meaning"), ...normalizeFields(optional, "optional")] };
  }
  private assertPrimaryMeaningSaved(workbookId: number, draft: WorkbookAttributesDraft): void {
    const proposed = draft.fields.find((field) => field.role === "meaning");
    const current = this.db.prepare("SELECT id FROM workbook_fields WHERE workbook_id = ? AND role = 'meaning' AND position = 1").get(workbookId) as { id: number } | undefined;
    if (proposed?.id === current?.id) return;
    if (proposed?.id === undefined) throw new ValidationError("Save a new meaning before making it the Primary Meaning.");
  }
  private normalizeTagsDraft(workbookId: number, draft: WorkbookTagsDraft): WorkbookTagsDraft {
    this.requireWorkbook(workbookId);
    const existingTypes = this.db.prepare("SELECT id FROM tag_types WHERE workbook_id = ?").all(workbookId) as Array<{ id: number }>;
    const existingTypeIds = new Set(existingTypes.map((row) => Number(row.id)));
    const existingTags = this.db.prepare("SELECT id, tag_type_id FROM tags WHERE workbook_id = ?").all(workbookId) as Array<{ id: number; tag_type_id: number }>;
    const existingTagsById = new Map(existingTags.map((row) => [Number(row.id), Number(row.tag_type_id)]));
    const usedTypeIds = new Set<number>(); const typeNames = new Set<string>(); const usedTagIds = new Set<number>();
    const types = draft.types.map((type) => {
      const name = trimRequired(type.name, "Tag type name"); const nameKey = name.toLocaleLowerCase();
      if (typeNames.has(nameKey)) throw new ValidationError("Tag type names must be unique.");
      typeNames.add(nameKey);
      if (type.id !== undefined) {
        if (!existingTypeIds.has(type.id)) throw new ValidationError(`Tag type '${name}' does not belong to this workbook.`);
        if (usedTypeIds.has(type.id)) throw new ValidationError("Tag type IDs must be unique.");
        usedTypeIds.add(type.id);
      }
      const tagNames = new Set<string>();
      const tags = type.tags.map((tag) => {
        const tagName = trimRequired(tag.name, "Tag name"); const tagKey = tagName.toLocaleLowerCase();
        if (tagNames.has(tagKey)) throw new ValidationError(`Tag names in ${name} must be unique.`);
        tagNames.add(tagKey);
        if (tag.id !== undefined) {
          if (type.id === undefined || existingTagsById.get(tag.id) !== type.id) throw new ValidationError(`Tag '${tagName}' does not belong to ${name}.`);
          if (usedTagIds.has(tag.id)) throw new ValidationError("Tag IDs must be unique.");
          usedTagIds.add(tag.id);
        }
        return { ...tag, name: tagName };
      });
      return { ...type, name, tags };
    });
    return { types };
  }
  private writeFields(workbookId: number, config: WorkbookConfigurationInput): void {
    const insert = this.db.prepare("INSERT INTO workbook_fields (workbook_id, field_key, role, position, label, language_code, is_required, is_visible, provenance, preset_key, is_active) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)");
    for (const field of config.meaningAttributes) insert.run(workbookId, field.key ?? `meaning_${field.position}`, "meaning", field.position, field.label, field.languageCode, 0, field.visible ? 1 : 0, "custom", null, 1);
    [...config.presetAttributes, ...config.optionalAttributes].forEach((field, index) => insert.run(workbookId, field.key, "optional", index + 1, field.label, field.languageCode, 0, field.visible ? 1 : 0, field.provenance ?? "custom", field.presetKey ?? null, isActiveAttribute(field) ? 1 : 0));
  }
  private syncFields(workbookId: number, config: WorkbookConfigurationInput): void {
    const existing = this.db.prepare("SELECT id, field_key, role FROM workbook_fields WHERE workbook_id = ?").all(workbookId) as Array<{ id: number; field_key: string; role: "meaning" | "optional" }>;
    const existingById = new Map(existing.map((row) => [Number(row.id), row]));
    const existingByKey = new Map(existing.map((row) => [String(row.field_key), row]));
    const desired = [
      ...config.meaningAttributes.map((field) => ({ field, role: "meaning" as const, key: field.key ?? `meaning_${field.position}` })),
      ...[...config.presetAttributes, ...config.optionalAttributes].map((field) => ({ field, role: "optional" as const, key: field.key })),
    ];
    const resolved = desired.map((item) => {
      const row = item.field.id === undefined ? existingByKey.get(item.key) : existingById.get(item.field.id);
      if (row && row.role !== item.role) throw new ValidationError(`Attribute '${item.field.label}' cannot change sections.`);
      if (item.field.id !== undefined && (!row || row.field_key !== item.key)) throw new ValidationError(`Attribute '${item.field.label}' does not belong to this workbook.`);
      return { ...item, row };
    });
    const retainedIds = new Set(resolved.flatMap((item) => item.row ? [Number(item.row.id)] : []));
    for (const row of existing) if (!retainedIds.has(Number(row.id))) this.db.prepare("DELETE FROM workbook_fields WHERE id = ? AND workbook_id = ?").run(row.id, workbookId);
    const maxPosition = Number((this.db.prepare("SELECT COALESCE(MAX(position), 0) AS value FROM workbook_fields WHERE workbook_id = ?").get(workbookId) as { value: number }).value);
    this.db.prepare("UPDATE workbook_fields SET position = position + ? WHERE workbook_id = ?").run(maxPosition + 100, workbookId);
    const update = this.db.prepare("UPDATE workbook_fields SET position=?, label=?, language_code=?, is_required=?, is_visible=?, is_active=? WHERE id=? AND workbook_id=?");
    const insert = this.db.prepare("INSERT INTO workbook_fields (workbook_id,field_key,role,position,label,language_code,is_required,is_visible,provenance,preset_key,is_active) VALUES (?,?,?,?,?,?,?,?,?,?,?)");
    const save = (field: MetadataAttribute, role: "meaning" | "optional", position: number, key: string, required: boolean, visible: boolean, existingId?: number) => {
      if (existingId !== undefined) update.run(position, field.label, field.languageCode, required ? 1 : 0, visible ? 1 : 0, isActiveAttribute(field) ? 1 : 0, existingId, workbookId);
      else {
        const result = insert.run(workbookId, key, role, position, field.label, field.languageCode, required ? 1 : 0, visible ? 1 : 0, field.provenance ?? "custom", field.presetKey ?? null, isActiveAttribute(field) ? 1 : 0);
        this.db.prepare("INSERT INTO entry_field_values (entry_id,field_id,workbook_id,value) SELECT id,?,?,'' FROM entries WHERE workbook_id=?").run(Number(result.lastInsertRowid), workbookId, workbookId);
      }
    };
    resolved.filter((item) => item.role === "meaning").forEach(({ field, key, row }, index) => {
      const resolvedKey = row?.field_key ?? (field.key || this.nextFieldKey(workbookId, "meaning"));
      save({ ...field, key: resolvedKey, role: "meaning", required: false, visible: field.visible ?? index === 0, displayOrder: index + 1 }, "meaning", index + 1, resolvedKey, false, field.visible ?? index === 0, row?.id);
    });
    resolved.filter((item) => item.role === "optional").forEach(({ field, key, row }, index) => save(field, "optional", index + 1, row?.field_key ?? key, false, field.visible, row?.id));
  }
  private nextFieldKey(workbookId: number, base: string): string {
    const used = new Set((this.db.prepare("SELECT field_key FROM workbook_fields WHERE workbook_id = ?").all(workbookId) as Array<{ field_key: string }>).map((row) => String(row.field_key)));
    let suffix = 1; let key = `${base}_${suffix}`;
    while (used.has(key)) key = `${base}_${++suffix}`;
    return key;
  }
  private writeInitialTagTypes(workbookId: number, types: TagTypeDraft[]): void {
    const addType = this.db.prepare("INSERT INTO tag_types (workbook_id, name, position, is_visible) VALUES (?, ?, ?, ?)");
    const addTag = this.db.prepare("INSERT INTO tags (tag_type_id, workbook_id, name) VALUES (?, ?, ?)");
    for (const [index, type] of types.entries()) {
      const typeId = Number(addType.run(workbookId, type.name, index + 1, type.visible ? 1 : 0).lastInsertRowid);
      for (const tag of type.tags) addTag.run(typeId, workbookId, tag.name);
    }
  }
  /** Forgets the learning record of an entry. A new entry has none, so its mark stays. */
  private resetEntryStats(entryId: number): void {
    this.db.prepare("DELETE FROM entry_test_history WHERE entry_id = ?").run(entryId);
    this.db.prepare(`UPDATE entry_stats SET test_count = 0, error_count = 0, last_tested = NULL, next_test_deadline = NULL, is_starred = 0, correct_streak = 0,
      review_soon = CASE WHEN last_tested IS NULL THEN review_soon ELSE 0 END WHERE entry_id = ?`).run(entryId);
  }
  private normalizeEntryMeanings(workbook: WorkbookRow, input: string[]): string[] {
    const values = workbook.meaningAttributes.map((_, index) => trimOptional(input[index]) ?? "");
    return values;
  }
  private validateEntryAssociations(workbookId: number, attributes: Record<string, string>, tagIds: number[]): void {
    const fields = new Set((this.db.prepare("SELECT field_key FROM workbook_fields WHERE workbook_id = ? AND role = 'optional'").all(workbookId) as Array<{ field_key: string }>).map((row) => String(row.field_key)));
    for (const key of Object.keys(attributes)) if (!fields.has(key)) throw new ValidationError(`Attribute '${key}' does not belong to this workbook.`);
    for (const tagId of new Set(tagIds)) if (!this.db.prepare("SELECT 1 FROM tags WHERE id = ? AND workbook_id = ?").get(tagId, workbookId)) throw new ValidationError(`Tag ${tagId} does not belong to this workbook.`);
  }
  private saveEntryValues(entryId: number, workbookId: number, meanings: string[], attributes: Record<string, string>): void {
    const fields = this.db.prepare("SELECT id, field_key, role, position FROM workbook_fields WHERE workbook_id = ?").all(workbookId) as Record<string, unknown>[];
    const insert = this.db.prepare("INSERT INTO entry_field_values (entry_id, field_id, workbook_id, value) VALUES (?, ?, ?, ?)");
    for (const field of fields) insert.run(entryId, Number(field.id), workbookId, field.role === "meaning" ? meanings[Number(field.position) - 1] ?? "" : attributes[String(field.field_key)] ?? "");
  }
  private saveEntryTags(entryId: number, workbookId: number, tagIds: number[]): void {
    this.db.prepare("DELETE FROM entry_tags WHERE entry_id = ?").run(entryId);
    const insert = this.db.prepare("INSERT INTO entry_tags (entry_id, tag_id, workbook_id) VALUES (?, ?, ?)");
    for (const tagId of new Set(tagIds)) insert.run(entryId, tagId, workbookId);
  }
  private requireWorkbook(workbookId: number): WorkbookRow { const workbook = this.getWorkbook(workbookId); if (!workbook) throw new Error(`Workbook with id ${workbookId} was not found.`); return workbook; }
  private requireEntry(entryId: number): EntryRow { const entry = this.getEntry(entryId); if (!entry) throw new Error(`Entry with id ${entryId} was not found.`); return entry; }
  private readCurrentWorkbookId(): number | null { const row = this.db.prepare("SELECT current_workbook_id FROM app_settings WHERE singleton_id = 1").get() as { current_workbook_id: number | null }; return row.current_workbook_id == null ? null : Number(row.current_workbook_id); }
  private firstWorkbookId(): number | null { const row = this.db.prepare("SELECT id FROM workbooks ORDER BY id LIMIT 1").get() as { id: number } | undefined; return row ? Number(row.id) : null; }
}
