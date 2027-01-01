import { kanaKey } from "../../domain/related-words.js";
import type { SpokenWord } from "../tts.js";

/** What the engine plans to say. Only the part that tells how it reads the text is described here. */
export type VoicevoxQuery = { accent_phrases?: { moras?: { text?: string }[] }[] };

/** Common words that the engine reads in a wrong or unusual way wherever they stand. */
const MISREAD: [RegExp, string][] = [
  [/何(?=です|でしょ|でも|だ|の|て)/g, "なん"],
  [/(?<=[こそあど]の)辺(?!り)/g, "へん"],
  [/(?<!その)他(?=の)/g, "ほか"],
  [/急(?=[いがぐげご])/g, "いそ"],
  [/数日/g, "すうじつ"],
  [/大掃除/g, "おおそうじ"],
  [/日本/g, "にほん"],
];

const NUMBER_BEFORE = /[\d０-９〇一二三四五六七八九十百千万億何数]$/;

/** The words to look after, from the last one to the first, so that a change does not move the ones that are still to come. */
function wordsToCheck(text: string, words: SpokenWord[]): SpokenWord[] {
  const known = words.map((word) => ({ ...word, readings: word.readings.map(kanaKey).filter((reading) => /^[ぁ-ゖー]+$/.test(reading)) }))
    .filter(({ readings }) => readings.length > 0);
  const common = MISREAD.flatMap(([pattern, reading]) => [...text.matchAll(pattern)].map(({ 0: match, index }) => ({ start: index, end: index + match.length, readings: [reading] })))
    .filter(({ start, end }) => !known.some((word) => word.start < end && start < word.end));
  return [...known, ...common].sort((a, b) => b.start - a.start);
}

/**
 * How a reading can sound inside a text, as a pattern: long vowels are spoken as おお and ええ, は and へ can be particles, and a word that
 * follows another one can begin with a voiced sound, such as ずし in 回転寿司.
 */
function soundPattern(reading: string): string {
  return [...reading].map((kana, index) => {
    const voiced = index ? [] : ["\u3099", "\u309a"].map((mark) => (kana + mark).normalize("NFC")).filter(({ length }) => length === 1);
    const before = reading[index - 1] ?? "";
    const others = kana === "ー" ? "あいうえお"
      : kana === "う" && /[おこごそぞとどのほぼぽもよょろ]/.test(before) ? "お"
      : kana === "い" && /[えけげせぜてでねへべぺめれ]/.test(before) ? "え"
      : kana === "は" && before ? "わ"
      : kana === "へ" && before ? "え" : "";
    return `[${[kana, ...voiced, others].join("").replace(/づ/g, "ず").replace(/ぢ/g, "じ").replace(/を/g, "お")}]`;
  }).join("");
}

function phrases({ accent_phrases }: VoicevoxQuery) {
  return Array.isArray(accent_phrases) ? accent_phrases : [];
}

function spokenKana(query: VoicevoxQuery): string {
  return kanaKey(phrases(query).flatMap(({ moras }) => moras ?? []).map(({ text }) => text ?? "").join(""));
}

/** Whether two readings of a text are the same except for one word, which now has the sounds of `pattern`. */
function changesOnlyWord(before: string, after: string, pattern: string): boolean {
  const word = new RegExp(pattern, "y");
  return [...after].some((_, start) => {
    word.lastIndex = start;
    const end = word.test(after) ? word.lastIndex : -1;
    return end > start && before.length >= start + after.length - end && before.startsWith(after.slice(0, start)) && before.endsWith(after.slice(end));
  });
}

function katakana(kana: string): string {
  return kana.replace(/[ぁ-ゖ]/g, (character) => String.fromCharCode(character.charCodeAt(0) + 0x60));
}

/** The ways to write a word with one of its kanji parts in kana, such as 水飲みば for 水飲み場, and after them the whole word in kana. */
function spellings(word: string, reading: string): string[][] {
  const parts = word.split(/([ぁ-ヿ]+)/);
  const kana = new RegExp(`^${parts.map((part, index) => index % 2 ? kanaKey(part) : part && "(.+)").join("")}$`).exec(reading)?.slice(1) ?? [];
  const inKana = parts.flatMap((part, index) => {
    if (index % 2 || !part) return [];
    const spoken = kana.shift();
    return spoken ? [spoken, katakana(spoken)].map((spelling) => [...parts.slice(0, index), spelling, ...parts.slice(index + 1)].join("")) : [];
  });
  return [inKana, [reading, katakana(reading)]];
}

/**
 * Asks the engine how it would say a text. When it reads a word in another way than it should, such as 角 as かく, it is asked again with
 * kana in that word. The best answers read the rest of the text as before: 今ナン for 今何 would turn いま into こん. A word after a number
 * is left alone, because the engine knows that 一泊 is いっぱく.
 */
export async function askWithReadings<Query extends VoicevoxQuery>(text: string, words: SpokenWord[], ask: (text: string) => Promise<Query>): Promise<Query> {
  let query = await ask(text);
  for (const { start, end, readings } of wordsToCheck(text, words)) {
    const before = text.slice(0, start), word = text.slice(start, end), after = text.slice(end), spoken = spokenKana(query);
    const isAlone = !/[\p{L}\p{N}]/u.test(before + after);
    const has = (reading: string, kana: string): boolean => new RegExp(isAlone ? `^${soundPattern(reading)}$` : soundPattern(reading)).test(kana);
    if (!spoken || readings.some((reading) => has(reading, spoken)) || NUMBER_BEFORE.test(before)) continue;
    const answers: { text: string; query: Query; keepsRest: boolean }[] = [];
    for (const [reading, group] of readings.flatMap((item) => spellings(word, item).map((spelled) => [item, spelled] as const))) {
      // Katakana is not taken for a particle, but hiragana can still be a word that the engine knows.
      for (const spelling of new Set(group.filter((item) => item !== word))) {
        const answer = { text: before + spelling + after, query: await ask(before + spelling + after) };
        const kana = spokenKana(answer.query);
        if (has(reading, kana)) answers.push({ ...answer, keepsRest: changesOnlyWord(spoken, kana, soundPattern(reading)) });
      }
      if (answers.some(({ keepsRest }) => keepsRest)) break;
    }
    // Among equals, the answer with the fewest pauses sounds most like one word.
    const best = answers.sort((a, b) => Number(b.keepsRest) - Number(a.keepsRest) || phrases(a.query).length - phrases(b.query).length)[0];
    if (best) ({ text, query } = best);
  }
  return query;
}
