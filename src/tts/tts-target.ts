import type { EntryRow, MetadataAttribute, WorkbookRow } from "../data/db.js";
import { entryAttributes, presetValue } from "../domain/attributes.js";
import { inflectedReadings } from "../domain/related-words.js";
import { highlightWord, parseExampleSentence, type StyledTextSpan } from "../domain/styled-text.js";
import type { SpokenWord } from "./tts.js";

export type TtsTarget = {
  kind: "vocabulary" | "example";
  text: string;
  /** Where the text has the entry's word, and how it is read there. */
  words: SpokenWord[];
};

function activeExampleField(workbook: WorkbookRow, index: number): MetadataAttribute | undefined {
  const key = `example_sentence_${index}`;
  return entryAttributes(workbook.metadataAttributes).find((field) => field.presetKey === key);
}

function speechTarget(kind: TtsTarget["kind"], workbook: WorkbookRow, entry: EntryRow, spans: StyledTextSpan[]): TtsTarget | null {
  // A suffix such as ~便 is written without its mark in a sentence.
  const [vocabulary, kana] = [entry.vocabulary, presetValue(workbook.metadataAttributes, entry, "kana")].map((value) => value.replace(/[~～〜]/g, "").trim());
  let text = "";
  const words: SpokenWord[] = [];
  for (const span of spans) {
    if (span.translation) continue;
    const spoken = text ? span.text : span.text.trimStart();
    const readings = span.highlight ? inflectedReadings(vocabulary, kana, spoken.replace(/[~～〜]/g, "")) : [];
    if (readings.length) words.push({ start: text.length, end: text.length + spoken.length, readings });
    text += spoken;
  }
  return text.trim() ? { kind, text: text.trimEnd(), words } : null;
}

export function ttsTargetForKey(workbook: WorkbookRow, entry: EntryRow, input: string): TtsTarget | null {
  if (input.toLowerCase() === "p") return speechTarget("vocabulary", workbook, entry, [{ text: entry.vocabulary.trim(), highlight: true }]);
  if (!/^[1-5]$/.test(input)) return null;
  const field = activeExampleField(workbook, Number(input));
  if (!field) return null;
  const value = entry.attributes[field.key] ?? "";
  return speechTarget("example", workbook, entry, highlightWord(parseExampleSentence(value) ?? [{ text: value, highlight: false }], entry.vocabulary));
}
