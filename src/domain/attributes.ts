import type { EntryRow, MetadataAttribute } from "../data/db.js";
import { LANGUAGE_PRESET_DEFINITIONS } from "./language-presets.js";

export function createPresetAttributes(languageCode: string | null): MetadataAttribute[] {
  return (languageCode ? LANGUAGE_PRESET_DEFINITIONS[languageCode]?.attributes ?? [] : []).map((field, index) => ({
    ...field, role: "optional", presetKey: field.key, active: true,
    required: false, visible: false, displayOrder: index + 1, provenance: "preset",
  }));
}

export function isActiveAttribute(field: MetadataAttribute): boolean {
  return !field.presetKey || field.active !== false;
}

export function entryAttributeValue(entry: EntryRow, field: Pick<MetadataAttribute, "key" | "role" | "displayOrder">): string {
  if (field.key === "vocab") return entry.vocabulary;
  // Meaning keys retain their identity when promotion changes the display order.
  if (field.role === "meaning") return entry.meanings[field.displayOrder - 1] ?? "";
  return entry.attributes[field.key] ?? "";
}

export function entryAttributes(fields: MetadataAttribute[]): MetadataAttribute[] {
  return fields.filter((field) => field.role === "optional" && isActiveAttribute(field));
}

/** The value of an active preset field, whatever it was renamed to. */
export function presetValue(fields: MetadataAttribute[], entry: Pick<EntryRow, "attributes">, presetKey: string): string {
  const field = entryAttributes(fields).find((item) => item.presetKey === presetKey);
  return field ? entry.attributes[field.key]?.trim() ?? "" : "";
}

/** The example sentences of an entry as they are saved, without the empty ones. */
export function exampleValues(fields: MetadataAttribute[], entry: Pick<EntryRow, "attributes">): string[] {
  return [1, 2, 3, 4, 5].map((number) => presetValue(fields, entry, `example_sentence_${number}`)).filter(Boolean);
}

export function isPresetActivationInput(input: string, key: { ctrl: boolean; meta?: boolean }): boolean {
  return !key.ctrl && !key.meta && input.toLowerCase() === "t";
}
