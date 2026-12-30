import { useMemo } from "react";
import type { EntryRow, TagType, WorkbookRow } from "../data/db.js";
import { buildEntryPage, type EntryPage } from "./display/entry-rows.js";
import { namedWords } from "./display/related-word-rows.js";
import { backend } from "./services.js";

/** An entry's page. Pass the same object while the entry stays the same, because each new one is looked up and laid out again. */
export function useEntryPage(workbook: WorkbookRow, entry: EntryRow | null, tagTypes: TagType[], width: number): EntryPage | null {
  const related = useMemo(() => entry ? backend.listRelatedEntries(entry.id, namedWords(workbook, entry)) : [], [workbook, entry]);
  return useMemo(() => entry && buildEntryPage({ workbook, entry, tagTypes, related, width }), [workbook, entry, tagTypes, related, width]);
}
