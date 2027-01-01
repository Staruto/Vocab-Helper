import { useMemo } from "react";
import type { EntryRow, ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import type { TypeResult } from "../domain/questions.js";
import { buildEntryPage, type EntryPage } from "./display/entry-rows.js";
import { namedWords } from "./display/related-word-rows.js";
import { backend } from "./services.js";

/** The entry that a draft would become. A new word has no ID yet. */
export function draftEntry(original: EntryRow | null, draft: ImportEntryInput, tagTypes: TagType[]): EntryRow {
  const saved: EntryRow = original ?? {
    id: 0, workbookId: 0, vocabulary: "", meaning: "", meanings: [], kanaText: null, attributes: {}, tags: [], createdAt: "", updatedAt: "",
    testCount: 0, errorCount: 0, tier: "gray", correctStreak: 0, starred: false, reviewSoon: false, lastTested: null, nextTestDeadline: null,
  };
  const tags = tagTypes.flatMap((type) => type.tags).filter((tag) => draft.tagIds.includes(tag.id));
  return { ...saved, vocabulary: draft.vocabulary, meaning: draft.meanings[0] ?? "", meanings: draft.meanings, attributes: draft.attributes, tags };
}

/** An entry's page. Pass the same objects while the entry stays the same, because each new one is laid out again. */
export function useEntryPage(workbook: WorkbookRow, entry: EntryRow | null, tagTypes: TagType[], width: number, types?: TypeResult[]): EntryPage | null {
  // Looked up again only for other words, so that typing in a draft stays quick.
  const words = entry ? namedWords(workbook, entry).join("\n") : "";
  const related = useMemo(() => entry?.id ? backend.listRelatedEntries(entry.id, words ? words.split("\n") : []) : [], [workbook, entry?.id, words]);
  return useMemo(() => entry && buildEntryPage({ workbook, entry, tagTypes, related, types, width }), [workbook, entry, tagTypes, related, types, width]);
}
