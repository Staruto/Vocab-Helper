import type { SimilarWord } from "./similar-words.js";

export type VerbDirection = "自" | "他";

/** A similar word or a verb pair item, with its explanation taken apart. Parts that are missing are empty. */
export type RelatedWord = { word: string; reading: string; direction: VerbDirection | ""; note: string; usage: string };

/** Makes readings comparable: katakana and hiragana are the same, and spaces do not count. */
export function kanaKey(text: string): string {
  return text.normalize("NFC").replace(/\s/g, "").replace(/[ァ-ヶ]/g, (kana) => String.fromCharCode(kana.charCodeAt(0) - 0x60));
}

/** The reading of a word, or an empty text when it only repeats a word written in kana. */
export function shownReading(word: string, reading: string): string {
  return kanaKey(word) === kanaKey(reading) ? "" : reading.trim();
}

/** The readings of an entry, which can have several, such as `あく / すく`. */
function readings(kana: string): string[] {
  return kana.split(/[,、，;；/／・]/).map(kanaKey).filter(Boolean);
}

/**
 * Whether an entry is read as given, so that 十分 (じゅうぶん) is not taken for 十分 (じゅっぷん). Without a reading on one of the sides,
 * nothing speaks against it.
 */
export function readsAs(kana: string, reading: string): boolean {
  return !reading.trim() || !kana.trim() || readings(kana).includes(kanaKey(reading));
}

/** Whether two entries share a reading. */
export function soundsLike(kana: string, otherKana: string): boolean {
  return readings(kana).some((reading) => readings(otherKana).includes(reading));
}

/** An inflected word in kana, such as `たって` for 建って, because 建つ is read `たつ`. */
export function inflectedReadings(word: string, kana: string, form: string): string[] {
  let stem = 0;
  while (stem < form.length && form[stem] === word[stem]) stem++;
  const ending = kanaKey(word.slice(stem));
  return readings(kana).filter((reading) => reading.endsWith(ending)).map((reading) => reading.slice(0, reading.length - ending.length) + kanaKey(form.slice(stem)));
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

export type Collocation = { phrase: string; /** Empty when none was written. */ translation: string };

/** Separates a translation in parentheses at the end, which can have parentheses of its own. Parentheses elsewhere belong to the phrase. */
function parseCollocation(text: string): Collocation {
  if (!/[)）]$/.test(text)) return { phrase: text, translation: "" };
  let depth = 0;
  let start = text.length;
  do {
    start--;
    if (/[)）]/.test(text[start])) depth++;
    if (/[(（]/.test(text[start])) depth--;
  } while (start > 0 && depth > 0);
  const phrase = text.slice(0, start).trim();
  return phrase && depth === 0 ? { phrase, translation: text.slice(start + 1, -1).trim() } : { phrase: text, translation: "" };
}

/**
 * Reads collocations such as `頭を下げる(to bow)、値段を下げる(to lower the price)`. They can have any usual separator, but separators
 * inside parentheses belong to the text there, and "/" needs spaces around it.
 */
export function parseCollocations(value: string): Collocation[] {
  const phrases = [""];
  let depth = 0;
  for (const [character] of value.matchAll(/\s+\/\s+|[^]/gu)) {
    if (/[(（]/.test(character)) depth++;
    if (/[)）]/.test(character)) depth = Math.max(0, depth - 1);
    if (depth === 0 && /^(?:[,;、，；／]|\s+\/\s+)$/.test(character)) phrases.push("");
    else phrases[phrases.length - 1] += character;
  }
  return phrases.map((phrase) => phrase.trim()).filter(Boolean).map(parseCollocation);
}
