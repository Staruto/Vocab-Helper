import type { EntryRow, ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import { entryAttributes, isActiveAttribute } from "./attributes.js";

export type EntryContent = Pick<EntryRow, "vocabulary" | "meanings" | "attributes"> & { tags: Array<{ id: number }> };
export type ImportPlanStatus = "new" | "changed" | "unchanged";
/** The entry a record writes to. Repeated records share one target; a new entry has no ID until it is saved. */
export type ImportTarget = { id: number | null };
export type ImportPlanItem = { status: ImportPlanStatus; target: ImportTarget; before: ImportEntryInput | null; after: ImportEntryInput };
export type ImportFieldChange = {
  label: string;
  kind: "value" | "tag";
  before: string;
  after: string;
  /** What the update takes away: the whole value, or the names of the tags it removes. */
  cleared: string[];
};

/** Fills in every optional field. Inactive presets keep their stored value; other missing fields become empty. */
export function preserveInactiveAttributes(workbook: WorkbookRow, attributes: Record<string, string>, current?: Pick<EntryRow, "attributes">): Record<string, string> {
  return Object.fromEntries(workbook.metadataAttributes.filter((field) => field.role === "optional").map((field) => [field.key,
    isActiveAttribute(field) ? attributes[field.key] ?? "" : current?.attributes[field.key] ?? "",
  ]));
}

export function entryContentMatches(current: EntryContent, input: ImportEntryInput): boolean {
  const tagIds = new Set(input.tagIds);
  return current.vocabulary === input.vocabulary
    && current.meanings.length === input.meanings.length
    && current.meanings.every((value, index) => value === input.meanings[index])
    && Object.keys(current.attributes).every((key) => current.attributes[key] === (input.attributes[key] ?? ""))
    && current.tags.length === tagIds.size
    && current.tags.every((tag) => tagIds.has(tag.id));
}

/** Vocabulary that looks the same matches even when its accents or voicing marks are encoded differently. */
export function vocabularyKey(vocabulary: string): string { return vocabulary.trim().normalize("NFC"); }

/**
 * Works out what importing the records in order does, without writing anything.
 * Both the preview and the save use this, so they always agree.
 */
export function planImport(workbook: WorkbookRow, existing: Array<EntryContent & { id: number }>, inputs: ImportEntryInput[]): ImportPlanItem[] {
  type Slot = { target: ImportTarget; content: EntryContent };
  const exact = new Map<string, Slot>();
  const byKey = new Map<string, Slot>();
  const addSlot = (vocabulary: string, slot: Slot) => {
    if (!exact.has(vocabulary)) exact.set(vocabulary, slot);
    if (!byKey.has(vocabularyKey(vocabulary))) byKey.set(vocabularyKey(vocabulary), slot);
  };
  // The oldest of several entries with the same vocabulary is the one that gets updated.
  for (const entry of [...existing].sort((left, right) => left.id - right.id)) {
    addSlot(entry.vocabulary, { target: { id: entry.id }, content: entry });
  }
  return inputs.map((input): ImportPlanItem => {
    const vocabulary = input.vocabulary.trim();
    const slot = exact.get(vocabulary) ?? byKey.get(vocabularyKey(vocabulary));
    const after: ImportEntryInput = {
      // An import never rewrites the vocabulary it matched.
      vocabulary: slot?.content.vocabulary ?? vocabulary, tagIds: [...new Set(input.tagIds)],
      meanings: workbook.meaningAttributes.map((_, index) => input.meanings[index]?.trim() ?? ""),
      attributes: preserveInactiveAttributes(workbook, input.attributes, slot?.content),
    };
    const content: EntryContent = { ...after, tags: after.tagIds.map((id) => ({ id })) };
    if (!slot) {
      const target: ImportTarget = { id: null };
      addSlot(vocabulary, { target, content });
      return { status: "new", target, before: null, after };
    }
    const { tags, vocabulary: storedVocabulary, meanings, attributes } = slot.content;
    const before: ImportEntryInput = { vocabulary: storedVocabulary, meanings, attributes, tagIds: tags.map((tag) => tag.id) };
    const status = entryContentMatches(slot.content, after) ? "unchanged" : "changed";
    slot.content = content;
    return { status, target: slot.target, before, after };
  });
}

/** Number of saved entries the plan changes. New entries have no test data to lose, so they do not count. */
export function countChangedEntries(plan: ImportPlanItem[]): number {
  return new Set(plan.filter((item) => item.status === "changed" && item.target.id !== null).map((item) => item.target)).size;
}

/** The fields one record adds, changes, or clears. */
export function importFieldChanges(item: ImportPlanItem, workbook: WorkbookRow, tagTypes: TagType[]): ImportFieldChange[] {
  const { before, after } = item;
  const values = [
    ...workbook.meaningAttributes.map((field, index) => ({ label: field.label, before: before?.meanings[index] ?? "", after: after.meanings[index] ?? "" })),
    ...entryAttributes(workbook.metadataAttributes).map((field) => ({ label: field.label, before: before?.attributes[field.key] ?? "", after: after.attributes[field.key] ?? "" })),
  ].filter((field) => field.before !== field.after)
    .map((field): ImportFieldChange => ({ ...field, kind: "value", cleared: field.after ? [] : [field.before] }));
  const tags = tagTypes.flatMap((type): ImportFieldChange[] => {
    const names = (ids: number[] = []) => type.tags.filter((tag) => ids.includes(tag.id)).map((tag) => tag.name);
    const old = names(before?.tagIds); const next = names(after.tagIds);
    if (old.join("\n") === next.join("\n")) return [];
    return [{ label: type.name, kind: "tag", before: old.join(", "), after: next.join(", "), cleared: old.filter((name) => !next.includes(name)) }];
  });
  return [...values, ...tags];
}
