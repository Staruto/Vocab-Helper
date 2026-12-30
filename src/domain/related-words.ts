import type { SimilarWord } from "./similar-words.js";

export type VerbDirection = "自" | "他";

/** A similar word or a verb pair item, with its explanation taken apart. Parts that are missing are empty. */
export type RelatedWord = { word: string; reading: string; direction: VerbDirection | ""; note: string; usage: string };

/** Makes readings comparable: katakana and hiragana are the same, and spaces do not count. */
function kanaKey(text: string): string {
  return text.normalize("NFC").replace(/\s/g, "").replace(/[ァ-ヶ]/g, (kana) => String.fromCharCode(kana.charCodeAt(0) - 0x60));
}

/** The reading of a word, or an empty text when it only repeats a word written in kana. */
export function shownReading(word: string, reading: string): string {
  return kanaKey(word) === kanaKey(reading) ? "" : reading.trim();
}

/** Whether kana can be the reading of a word: the kana inside the word must appear in it in the same order. */
function isReadingOf(text: string, word: string): boolean {
  const kana = kanaKey(text);
  if (!/^[ぁ-ゖー]+$/.test(kana)) return false;
  const pattern = kanaKey(word).split(/([ぁ-ゖー]+)/).map((part, index) => index % 2 ? part : part && ".+").join("");
  return new RegExp(`^${pattern}$`).test(kana);
}

/**
 * Takes apart an explanation such as `しまる, 自動詞, to close by itself: ドアが閉まる`. The reading comes first and may be left out,
 * like every other part. Only verbs with a direction have a usage after the colon; elsewhere a colon is part of the text.
 */
export function parseRelatedWord({ word, explanation = "" }: SimilarWord): RelatedWord {
  let note = explanation.trim();
  let reading = "";
  const first = /^([^,、，:：;；]+)(?:[,、，:：;；]\s*|$)/.exec(note);
  if (first && isReadingOf(first[1], word)) {
    reading = shownReading(word, first[1]);
    note = note.slice(first[0].length);
  }
  const verb = /^(自|他)動詞\s*(?:[,、，:：;；]\s*|$)/.exec(note);
  if (!verb) return { word, reading, direction: "", note, usage: "" };
  note = note.slice(verb[0].length);
  const usage = /^(.*)[:：]\s*(.*)$/.exec(note);
  return { word, reading, direction: verb[1] as VerbDirection, note: (usage ? usage[1] : note).trim(), usage: usage ? usage[2].trim() : "" };
}

export function oppositeDirection(direction: VerbDirection | ""): VerbDirection | "" {
  return direction === "自" ? "他" : direction === "他" ? "自" : "";
}

/** Splits collocations at any usual separator. Separators inside parentheses belong to the phrase, and "/" needs spaces around it. */
export function splitPhrases(value: string): string[] {
  const phrases = [""];
  let depth = 0;
  for (const [character] of value.matchAll(/\s+\/\s+|[^]/gu)) {
    if (/[(（]/.test(character)) depth++;
    if (/[)）]/.test(character)) depth = Math.max(0, depth - 1);
    if (depth === 0 && /^(?:[,;、，；／]|\s+\/\s+)$/.test(character)) phrases.push("");
    else phrases[phrases.length - 1] += character;
  }
  return phrases.map((phrase) => phrase.trim()).filter(Boolean);
}
