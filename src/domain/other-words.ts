import type { EntryRow, MetadataAttribute, TagType, WorkbookRow } from "../data/db.js";
import { isActiveAttribute } from "./attributes.js";

/** The words of the other workbooks of the same language, with their values in the fields of the open workbook. */
export type OtherWords = { entries: EntryRow[]; tagTypes: TagType[] };

/** The field of another workbook that says the same as `field`: the same preset, the same name, or else also the primary meaning. */
function matchingField(field: MetadataAttribute, fields: MetadataAttribute[]): MetadataAttribute | undefined {
  if (field.presetKey) return fields.find((other) => other.presetKey === field.presetKey && isActiveAttribute(other));
  const sameRole = fields.filter((other) => other.role === field.role && !other.presetKey);
  const label = field.label.trim().toLocaleLowerCase();
  return sameRole.find((other) => other.label.trim().toLocaleLowerCase() === label)
    ?? (field.role === "meaning" && field.displayOrder === 1 ? sameRole.find((other) => other.displayOrder === 1) : undefined);
}

/** Entries of `from` as the list and the search of `to` read them: every value under the field of `to` that it belongs to. */
export function alignEntries(entries: EntryRow[], from: Pick<WorkbookRow, "metadataAttributes">, to: Pick<WorkbookRow, "metadataAttributes">): EntryRow[] {
  const pairs = to.metadataAttributes.filter(({ role }) => role !== "vocabulary").map((field) => ({ field, source: matchingField(field, from.metadataAttributes) }));
  const meaningPairs = pairs.filter(({ field }) => field.role === "meaning").sort((a, b) => a.field.displayOrder - b.field.displayOrder);
  const optionalPairs = pairs.filter(({ field }) => field.role === "optional");
  return entries.map((entry) => {
    const meanings = meaningPairs.map(({ source }) => source ? entry.meanings[source.displayOrder - 1] ?? "" : "");
    const attributes = Object.fromEntries(optionalPairs.map(({ field, source }) => [field.key, source ? entry.attributes[source.key] ?? "" : ""]));
    return { ...entry, meaning: meanings[0] ?? "", meanings, attributes };
  });
}
