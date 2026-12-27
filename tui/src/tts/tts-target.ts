import type { EntryRow, MetadataAttribute, WorkbookRow } from "../data/db.js";
import { entryAttributes } from "../domain/attributes.js";
import { parseExampleSentence } from "../domain/styled-text.js";

export type TtsTarget = {
  kind: "vocabulary" | "example";
  text: string;
};

function activeExampleField(workbook: WorkbookRow, index: number): MetadataAttribute | undefined {
  const key = `example_sentence_${index}`;
  return entryAttributes(workbook.metadataAttributes).find((field) => field.presetKey === key);
}

function exampleSpeechText(value: string): string {
  const spans = parseExampleSentence(value);
  if (!spans) return value.trim();
  return spans.filter((span) => !span.translation).map((span) => span.text).join("").trim();
}

export function ttsTargetForKey(workbook: WorkbookRow, entry: EntryRow, input: string): TtsTarget | null {
  if (input.toLowerCase() === "p") {
    const text = entry.vocabulary.trim();
    return text ? { kind: "vocabulary", text } : null;
  }
  if (!/^[1-5]$/.test(input)) return null;
  const field = activeExampleField(workbook, Number(input));
  if (!field) return null;
  const text = exampleSpeechText(entry.attributes[field.key] ?? "");
  return text ? { kind: "example", text } : null;
}

export function ttsHint(workbook: WorkbookRow, supportsLanguage: (languageCode: string) => boolean): string | null {
  const languageCode = workbook.vocabularyLanguageCode;
  return languageCode && supportsLanguage(languageCode) ? "P vocabulary | 1-5 examples | S stop" : null;
}
