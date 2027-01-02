import type { EntryRow, ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import { entryAttributes, isActiveAttribute, presetValue } from "./attributes.js";
import { soundsLike } from "./related-words.js";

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
 *
 * Words with one spelling are told apart by their readings, such as 十分 (じゅっぷん) and 十分 (じゅうぶん). A record with a reading that no
 * entry has corrects the reading of an entry, unless another record is about that entry. `leftOut` are the records that are not imported,
 * because they too show that an entry is another word.
 */
export function planImport(workbook: WorkbookRow, existing: Array<EntryContent & { id: number }>, inputs: ImportEntryInput[], leftOut: ImportEntryInput[] = []): ImportPlanItem[] {
  type Slot = { target: ImportTarget; content: EntryContent };
  const reading = (content: Pick<EntryRow, "attributes">) => presetValue(workbook.metadataAttributes, content, "kana");
  const slots = new Map<string, Slot[]>();
  const readings = new Map<string, string[]>();
  const append = <T>(groups: Map<string, T[]>, vocabulary: string, item: T) => {
    const key = vocabularyKey(vocabulary);
    groups.set(key, [...groups.get(key) ?? [], item]);
  };
  // The oldest of several entries that fit is the one that gets updated.
  for (const entry of [...existing].sort((left, right) => left.id - right.id)) append(slots, entry.vocabulary, { target: { id: entry.id }, content: entry });
  for (const record of [...inputs, ...leftOut]) append(readings, record.vocabulary, reading(record));
  const findSlot = (vocabulary: string, kana: string): Slot | undefined => {
    const key = vocabularyKey(vocabulary);
    const sameKey = slots.get(key) ?? [];
    const exact = sameKey.filter((slot) => slot.content.vocabulary === vocabulary);
    const candidates = [...exact, ...sameKey.filter((slot) => !exact.includes(slot))];
    return candidates.find((slot) => soundsLike(reading(slot.content), kana))
      ?? candidates.find((slot) => !kana || !reading(slot.content))
      ?? candidates.find((slot) => !readings.get(key)?.some((other) => soundsLike(reading(slot.content), other)));
  };
  return inputs.map((input): ImportPlanItem => {
    const vocabulary = input.vocabulary.trim();
    const slot = findSlot(vocabulary, reading(input));
    const after: ImportEntryInput = {
      // An import never rewrites the vocabulary it matched.
      vocabulary: slot?.content.vocabulary ?? vocabulary, tagIds: [...new Set(input.tagIds)],
      meanings: workbook.meaningAttributes.map((_, index) => input.meanings[index]?.trim() ?? ""),
      attributes: preserveInactiveAttributes(workbook, input.attributes, slot?.content),
    };
    const content: EntryContent = { ...after, tags: after.tagIds.map((id) => ({ id })) };
    if (!slot) {
      const target: ImportTarget = { id: null };
      append(slots, vocabulary, { target, content });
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
