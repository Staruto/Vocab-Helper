import { createHash } from "node:crypto";
import type { EntryRow, MetadataAttribute } from "../data/db.js";
import { presetValue } from "./attributes.js";
import { vocabularyKey } from "./import-plan.js";
import { kanaKey } from "./related-words.js";
import type { SavedWord } from "./saved-words.js";
import { parseSimilarWords } from "./similar-words.js";

/** A meaning that a Listening question offers, and the word that it belongs to. */
export type MeaningChoice = Pick<SavedWord, "entryId" | "vocabulary" | "kana" | "meaning">;

/** An answer to a Listening question: the entry whose meaning was chosen, or "I don't know". */
export type ListeningAnswer = number | "unknown";

const WRONG_CHOICES = 3;
/** The wrong meanings are some of this many closest words, so that a word gets others in its next test. */
const CLOSEST_WORDS = 6;
/** How much worse than the three closest ones these words can be. */
const MAX_DISTANCE_STEP = 0.5;

const LONG_VOWELS: ReadonlyArray<[sound: RegExp, long: string]> = [
  [/(?<=[おこごそぞとどのほぼぽもよょろ])[うお]/g, "ー"], [/(?<=[えけげせぜてでねへべぺめれ])[いえ]/g, "ー"],
  [/(?<=[うくぐすずつぬふぶぷむゆゅる])う/g, "ー"], [/(?<=[あかがさざただなはばぱまやゃらわ])あ/g, "ー"], [/(?<=[いきぎしじちにひびぴみり])い/g, "ー"],
];

/** How a reading sounds, as a list of beats such as と, ー, きょ, ー. Words that sound the same have the same ones, such as おおきい and おーきー. */
function beats(reading: string): string[] {
  const kana = kanaKey(reading).replace(/ぢ/g, "じ").replace(/づ/g, "ず").replace(/[^ぁ-ゖー]/g, "");
  return LONG_VOWELS.reduce((text, [sound, long]) => text.replace(sound, long), kana).match(/[ぁ-ゖー][ゃゅょぁぃぅぇぉ]?/g) ?? [];
}

const unvoiced = (beat: string): string => beat.normalize("NFD").replace(/[\u3099\u309a]/g, "");
/** A long vowel and a small っ are easy to miss. */
const missCost = (beat: string): number => beat === "ー" || beat === "っ" ? 0.5 : 1;
const mixUpCost = (left: string, right: string): number => left === right ? 0 : unvoiced(left) === unvoiced(right) ? 0.5 : 1;

/** What one beat more or less adds, because a longer word is easy to tell from a short one. */
const LENGTH_COST = 0.1;

/** How much two words differ by ear: 0 when they sound the same, and 1 or more when they have nothing in common. */
function soundDistance(left: string[], right: string[]): number {
  let row = right.reduce((costs, beat) => [...costs, costs[costs.length - 1] + missCost(beat)], [0]);
  for (const beat of left) {
    const next = [row[0] + missCost(beat)];
    right.forEach((other, index) => next.push(Math.min(next[index] + missCost(other), row[index + 1] + missCost(beat), row[index] + mixUpCost(beat, other))));
    row = next;
  }
  return row[right.length] / Math.max(1, left.length, right.length) + Math.abs(left.length - right.length) * LENGTH_COST;
}

/** What someone hears of a word without knowing it. Meanings that do not fit it would give the answer away. */
function wordShape({ vocabulary, meaning }: Pick<SavedWord, "vocabulary" | "meaning">): string {
  if (/する$/.test(vocabulary)) return "する";
  if (/(?:です|ます|ません|ました|ください)$/.test(vocabulary)) return "phrase";
  if (/[一-龯々][ぁ-ん]*[うくぐすつぬぶむる]$|^[ぁ-ん]+る$/.test(vocabulary) || (/^to /i.test(meaning) && /[うくぐすつぬぶむる]$/.test(vocabulary))) return "verb";
  return /[一-龯々ぁ-ん]い$/.test(vocabulary) ? "adjective" : "";
}

const COMMON_WORDS = new Set("about along away back come from give have into keep like make more much off one ones one's out over person place put some someone something take that the thing things time used very way with without".split(" "));

/** Words that say what a meaning is about, such as angry for `to get angry at`. Two meanings that share one are too close to choose between. */
function keyWords(meaning: string): string[] {
  return meaning.toLowerCase().replace(/\([^)]*\)|（[^）]*）/g, "").split(/[^\p{L}']+/u).filter((word) => word.length > 3 && !COMMON_WORDS.has(word));
}

/** The single meanings of a text such as `to choose; to pick (a person)`. */
function singleMeanings(text: string): string[] {
  return text.toLowerCase().replace(/\([^)]*\)|（[^）]*）/g, "").split(/[;,/、，；／]/).map((meaning) => meaning.trim().replace(/^(?:to|an?|the) /, "")).filter(Boolean);
}

/** Whether two texts have a single meaning in common. */
function sharesMeaning(left: string, right: string): boolean {
  const meanings = singleMeanings(right);
  return singleMeanings(left).some((meaning) => meanings.includes(meaning));
}

/** Without notes that show the word itself, such as 平日 in `weekdays (平日)`. */
function withoutWordNotes(meaning: string): string {
  return meaning.replace(/\s*[(（][^()（）]*[\u3040-\u30ff\u4e00-\u9fff][^()（）]*[)）]/g, "").trim() || meaning;
}

/** A word as someone hears it: each of its readings in beats. */
type HeardWord = { choice: MeaningChoice; sounds: string[][] };

function heardWord({ entryId, vocabulary, kana, meaning }: MeaningChoice): HeardWord {
  return {
    choice: { entryId, vocabulary, kana, meaning: withoutWordNotes(meaning) },
    sounds: (kana.trim() || vocabulary).split(/[,、，;；/／・]/).map(beats).filter((sound) => sound.length),
  };
}

/** Whether the meaning of one word could be right for the other one too: they sound the same, or mean something similar. */
function areTooClose({ choice, sounds }: HeardWord, other: HeardWord): boolean {
  return sharesMeaning(choice.meaning, other.choice.meaning) || keyWords(choice.meaning).some((word) => keyWords(other.choice.meaning).includes(word))
    || sounds.some((sound) => other.sounds.some((otherSound) => sound.join("") === otherSound.join("")));
}

/** How easy the meaning of another word is to rule out, by its sound, its kind of word, and how its meaning looks. */
function choiceDistance({ choice, sounds }: HeardWord, other: HeardWord): number {
  const isAction = ({ meaning }: MeaningChoice): boolean => /^to /i.test(meaning);
  return soundDistance(sounds[0] ?? [], other.sounds[0] ?? []) + (wordShape(choice) === wordShape(other.choice) ? 0 : 1)
    + (isAction(choice) === isAction(other.choice) ? 0 : 0.3) + Math.abs(choice.meaning.length - other.choice.meaning.length) / 150;
}

/** An order that looks random, but is always the same for the same numbers. */
function shuffled(choices: MeaningChoice[], ...numbers: number[]): MeaningChoice[] {
  const place = ({ entryId }: MeaningChoice): string => createHash("sha256").update([...numbers, entryId].join()).digest("hex");
  return choices.map((choice) => ({ choice, place: place(choice) })).sort((left, right) => left.place < right.place ? -1 : 1).map(({ choice }) => choice);
}

/**
 * The meanings to choose from after hearing a word: its own, and up to three of words that sound like it. Left out are words that sound the
 * same, such as 聞く and 効く, and words with a similar meaning, because their meanings would be right too. Every test has other wrong
 * meanings, and every round another order.
 */
export function meaningChoices(entry: EntryRow, fields: MetadataAttribute[], savedWords: readonly SavedWord[], round: number): MeaningChoice[] {
  const asked = heardWord({ entryId: entry.id, vocabulary: entry.vocabulary, kana: presetValue(fields, entry, "kana"), meaning: entry.meaning });
  const similar = new Set((parseSimilarWords(presetValue(fields, entry, "similar_words")) ?? []).map(({ word }) => vocabularyKey(word)));
  const others = savedWords.filter((word) => word.workbookId === entry.workbookId && word.entryId !== entry.id && word.meaning.trim() && !similar.has(vocabularyKey(word.vocabulary)))
    .map(heardWord).map((word) => ({ word, distance: choiceDistance(asked, word) })).sort((left, right) => left.distance - right.distance || left.word.choice.entryId - right.word.choice.entryId);
  const close: typeof others = [];
  for (const other of others) {
    if (close.length === CLOSEST_WORDS || other.distance > (close[WRONG_CHOICES - 1]?.distance ?? Infinity) + MAX_DISTANCE_STEP) break;
    if (![asked, ...close.map(({ word }) => word)].some((word) => areTooClose(word, other.word))) close.push(other);
  }
  const wrong = shuffled(close.map(({ word }) => word.choice), entry.id, entry.testCount).slice(0, WRONG_CHOICES);
  return shuffled([asked.choice, ...wrong], entry.id, entry.testCount, round);
}
