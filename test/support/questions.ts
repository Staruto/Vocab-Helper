import type { EntryRow, WorkbookRow } from "../../src/data/db.js";
import type { Question } from "../../src/domain/questions.js";

/** A question that asks for a word with its meaning. */
export function meaningQuestion(entry: EntryRow): Question {
  return { entry, type: "meaning", sentences: [], openTypes: [] };
}

/** The attributes of a word, from the names of the presets. */
export function presetAttributes({ metadataAttributes }: Pick<WorkbookRow, "metadataAttributes">, values: Record<string, string>): Record<string, string> {
  return Object.fromEntries(metadataAttributes.flatMap(({ key, presetKey }) => presetKey && values[presetKey] ? [[key, values[presetKey]]] : []));
}
