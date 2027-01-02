import { PracticeSessionResult, CreateWorkbookInput, defaultDbPath, EntryRow, EntryUpdateOptions, ImportEntryInput, ImportOptions, ImportResult, MeaningAttribute, MeaningPromotionImpact, MetadataAttribute, NewWorkbookSettings, RelatedEntry, TagType, TagUpdateImpact, WorkbookSettingsChanges, WorkbookAttributesDraft, WorkbookRow, WorkbookSummary, WorkbookTagsDraft, WorkbookUpdateImpact, VocabularyRepository } from "./db.js";

import type { ListOrder } from "../domain/list-order.js";
import type { OtherWords } from "../domain/other-words.js";
import type { PracticeWord, Question, TestSettings, TestType, TypeResult, TypeScore } from "../domain/questions.js";
import type { SavedWord } from "../domain/saved-words.js";

export class VocabularyBackend {
  private readonly repository: VocabularyRepository;

  constructor(dbPath: string = defaultDbPath()) {
    this.repository = new VocabularyRepository(dbPath);
  }

  listEntries(workbookId?: number): EntryRow[] {
    return this.repository.listEntries(workbookId);
  }

  listRelatedEntries(entryId: number, words: string[]): RelatedEntry[] {
    return this.repository.listRelatedEntries(entryId, words);
  }

  listSavedWords(workbookId: number): SavedWord[] {
    return this.repository.listSavedWords(workbookId);
  }

  listOtherWorkbooks(workbookId: number): WorkbookRow[] {
    return this.repository.listOtherWorkbooks(workbookId);
  }

  listOtherWords(workbookId: number): OtherWords {
    return this.repository.listOtherWords(workbookId);
  }

  setWorkbookListOrder(workbookId: number, order: ListOrder): WorkbookRow {
    return this.repository.setWorkbookListOrder(workbookId, order);
  }

  listWorkbooks(): WorkbookSummary[] {
    return this.repository.listWorkbooks();
  }

  getWorkbook(workbookId: number): WorkbookRow | null {
    return this.repository.getWorkbook(workbookId);
  }

  updateWorkbookSettings(
    workbookId: number,
    name: string,
    vocabularyLabel: string,
    vocabularyLanguageCode: string | null,
    meaningAttributes: MeaningAttribute[],
  ): WorkbookRow {
    return this.repository.updateWorkbookSettings(workbookId, name, vocabularyLabel, vocabularyLanguageCode, meaningAttributes);
  }

  listMeaningAttributes(workbookId: number): MeaningAttribute[] {
    return this.repository.listMeaningAttributes(workbookId);
  }

  createWorkbook(
    name: string,
    vocabularyLabel = "Vocabulary",
    vocabularyLanguageCode: string | null = null,
    meaningAttributes: MeaningAttribute[] = [{ position: 1, label: "Primary Meaning", languageCode: null }],
  ): WorkbookRow {
    return this.repository.createWorkbook(name, vocabularyLabel, vocabularyLanguageCode, meaningAttributes);
  }

  createConfiguredWorkbook(input: CreateWorkbookInput, settings?: NewWorkbookSettings): WorkbookRow { return this.repository.createConfiguredWorkbook(input, settings); }

  deleteWorkbook(workbookId: number): number | null {
    return this.repository.deleteWorkbook(workbookId);
  }

  getCurrentWorkbookId(): number | null {
    return this.repository.getCurrentWorkbookId();
  }

  setCurrentWorkbookId(workbookId: number): WorkbookRow {
    return this.repository.setCurrentWorkbookId(workbookId);
  }

  countEntries(workbookId?: number): number {
    return this.repository.countEntries(workbookId);
  }

  getTierColorsEnabled(): boolean { return this.repository.getTierColorsEnabled(); }
  getTierSelectionEnabled(): boolean { return this.repository.getTierSelectionEnabled(); }
  getListStarsEnabled(): boolean { return this.repository.getListStarsEnabled(); }
  getListReviewMarksEnabled(): boolean { return this.repository.getListReviewMarksEnabled(); }
  getProfileChartEnabled(): boolean { return this.repository.getProfileChartEnabled(); }
  setProfileChartEnabled(enabled: boolean): boolean { return this.repository.setProfileChartEnabled(enabled); }
  getWorkbookProgressEnabled(): boolean { return this.repository.getWorkbookProgressEnabled(); }
  getTtsSettings() { return this.repository.getTtsSettings(); }
  setWorkbookProgressEnabled(enabled: boolean): boolean { return this.repository.setWorkbookProgressEnabled(enabled); }
  setWorkbookImportFilePath(workbookId: number, path: string | null): WorkbookRow { return this.repository.setWorkbookImportFilePath(workbookId, path); }
  setWorkbookDailyGoal(workbookId: number, goal: number | null): WorkbookRow { return this.repository.setWorkbookDailyGoal(workbookId, goal); }
  updateWorkbookSettingsSections(workbookId: number, changes: WorkbookSettingsChanges, confirmDataLoss = false): WorkbookRow {
    return this.repository.updateWorkbookSettingsSections(workbookId, changes, confirmDataLoss);
  }
  listDailyPractice(workbookId: number): import("./db.js").DailyPracticeRow[] { return this.repository.listDailyPractice(workbookId); }
  getEntryStats(entryId: number) { return this.repository.getEntryStats(entryId); }
  completePracticeSession(workbookId: number, results: PracticeSessionResult[], completedDay: string): EntryRow[] { return this.repository.completePracticeSession(workbookId, results, completedDay); }
  listPracticeOrder(workbookId: number): PracticeWord[] { return this.repository.listPracticeOrder(workbookId); }
  countLearnedToday(workbookId: number): number { return this.repository.countLearnedToday(workbookId); }
  listPracticeQuestions(workbookId: number, words: PracticeWord[], types: TestType[]): Question[] { return this.repository.listPracticeQuestions(workbookId, words, types); }
  selectPracticeQuestions(workbookId: number, settings: TestSettings): Question[] { return this.repository.selectPracticeQuestions(workbookId, settings); }
  listTypeResults(entryId: number): TypeResult[] { return this.repository.listTypeResults(entryId); }
  listComingReviews(workbookId: number, today: string, days: number): number[] { return this.repository.listComingReviews(workbookId, today, days); }
  listTypeScores(workbookId: number, from: string, to: string): TypeScore[] { return this.repository.listTypeScores(workbookId, from, to); }
  setReviewSoon(entryId: number, reviewSoon: boolean): EntryRow { return this.repository.setReviewSoon(entryId, reviewSoon); }
  setStarred(entryId: number, starred: boolean): EntryRow { return this.repository.setStarred(entryId, starred); }
  increasePriority(entryId: number): EntryRow { return this.repository.increasePriority(entryId); }
  decreasePriority(entryId: number): EntryRow { return this.repository.decreasePriority(entryId); }

  getEntry(entryId: number): EntryRow | null {
    return this.repository.getEntry(entryId);
  }

  addEntry(workbookId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[]): EntryRow {
    return this.repository.addEntry(workbookId, vocabulary, meaning, meanings, attributes, tagIds);
  }

  importEntries(workbookId: number, entries: ImportEntryInput[], options?: ImportOptions): ImportResult {
    return this.repository.importEntries(workbookId, entries, options);
  }

  updateEntry(entryId: number, vocabulary: string, meaning: string, meanings?: string[], attributes?: Record<string, string>, tagIds?: number[], options?: EntryUpdateOptions): EntryRow {
    return this.repository.updateEntry(entryId, vocabulary, meaning, meanings, attributes, tagIds, options);
  }

  deleteEntry(entryId: number): void {
    this.repository.deleteEntry(entryId);
  }

  listMetadataAttributes(workbookId: number): MetadataAttribute[] { return this.repository.listMetadataAttributes(workbookId); }
  getMeaningPromotionImpact(workbookId: number, fieldId: number): MeaningPromotionImpact { return this.repository.getMeaningPromotionImpact(workbookId, fieldId); }
  previewWorkbookAttributesUpdate(workbookId: number, draft: WorkbookAttributesDraft): WorkbookUpdateImpact { return this.repository.previewWorkbookAttributesUpdate(workbookId, draft); }
  updateWorkbookAttributes(workbookId: number, draft: WorkbookAttributesDraft, confirmDataLoss = false): WorkbookRow { return this.repository.updateWorkbookAttributes(workbookId, draft, confirmDataLoss); }
  listTagTypes(workbookId: number): TagType[] { return this.repository.listTagTypes(workbookId); }
  previewWorkbookTagsUpdate(workbookId: number, draft: WorkbookTagsDraft): TagUpdateImpact { return this.repository.previewWorkbookTagsUpdate(workbookId, draft); }

  close(): void {
    this.repository.close();
  }
}
