import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { meaningChoices } from "../../src/domain/listening.js";
import { presetAttributes } from "../support/questions.js";

type Word = [vocabulary: string, kana: string, meaning: string, presets?: Record<string, string>];

/** What a workbook with these words offers for the first one, after this many tests, and in this round. */
function choicesFor(words: Word[], otherWorkbook: Word[] = []): (tests: number, round: number) => string[] {
  const repository = new VocabularyRepository(":memory:");
  try {
    const [id] = [words, otherWorkbook].map((list, index) => {
      const workbook = repository.createWorkbook(`N${4 + index}`, "日本語", "JP");
      for (const [vocabulary, kana, meaning, presets] of list) repository.addEntry(workbook.id, vocabulary, meaning, undefined, presetAttributes(workbook, { kana, ...presets }));
      return workbook.id;
    });
    const entry = repository.listEntries(id).find(({ vocabulary }) => vocabulary === words[0][0])!;
    const fields = repository.getWorkbook(id)!.metadataAttributes, savedWords = repository.listSavedWords(id);
    return (testCount, round) => {
      const choices = meaningChoices({ ...entry, testCount }, fields, savedWords, round);
      assert.equal(choices.filter(({ entryId }) => entryId === entry.id).length, 1);
      return choices.map(({ meaning }) => meaning);
    };
  } finally { repository.close(); }
}

const offered = (words: Word[], otherWorkbook?: Word[]): string[] => choicesFor(words, otherWorkbook)(0, 0).sort();

const CLOSE: Word = ["閉まる", "しまる", "to close; to be shut"];
const VERBS: Word[] = [["集まる", "あつまる", "to gather"], ["止まる", "とまる", "to stop"], ["決まる", "きまる", "to be decided"]];
const OTHERS: Word[] = [["島", "しま", "island"], ["警察", "けいさつ", "police"], ["締まり", "しまり", "tightness"], ["規則", "きそく", "rule"]];

test("the wrong meanings belong to words that sound like the right one", () => {
  assert.deepEqual(offered([CLOSE, ...OTHERS, ...VERBS]), ["to be decided", "to close; to be shut", "to gather", "to stop"]);
  // A noun gets nouns, a する verb gets する verbs, and a long vowel counts as close to a short one.
  const nouns: Word[] = [["主人", "しゅじん", "husband"], ["住所", "じゅうしょ", "address"], ["場所", "ばしょ", "place"], ["重要", "じゅうよう", "importance"]];
  assert.ok(offered([["受賞", "じゅしょう", "prize"], ...VERBS, ...nouns]).every((meaning) => !meaning.startsWith("to ")));
  const actions: Word[] = [["倒産する", "とうさんする", "to go bankrupt"], ["生産する", "せいさんする", "to produce"], ["相談する", "そうだんする", "to consult"], ["換算する", "かんさんする", "to convert"]];
  assert.deepEqual(offered([...actions, ["父さん", "とうさん", "dad"], ...VERBS]), ["to consult", "to convert", "to go bankrupt", "to produce"]);
});

test("a meaning that could be right too is not offered", () => {
  const listen: Word = ["聞く", "きく", "to listen; to ask", { similar_words: "{尋ねる} (to inquire)" }];
  const wrong: Word[] = [
    ["効く", "キク", "to be effective"], // The same sound.
    ["質問する", "しつもんする", "to ask"], ["聴き取る", "ききとる", "to listen closely"], // The same meaning, or close to it.
    ["尋ねる", "たずねる", "to inquire"], // Listed as a similar word.
  ];
  assert.deepEqual(offered([listen, ...wrong, ...VERBS]), ["to be decided", "to gather", "to listen; to ask", "to stop"]);
  // Two wrong meanings are never the same either, and only words of this workbook are offered.
  assert.deepEqual(offered([listen, ["止まる", "とまる", "to stop"], ["止む", "やむ", "to stop"]], VERBS), ["to listen; to ask", "to stop"]);
});

test("a note that holds the word itself is cut from a meaning", () => {
  assert.deepEqual(offered([["平日", "へいじつ", "weekday (平日)"], ["手術", "しゅじゅつ", "surgery（手術・オペ） (medicine)"]]), ["surgery (medicine)", "weekday"]);
  assert.deepEqual(offered([["平日", "へいじつ", "(平日)"]]), ["(平日)"]);
});

test("every round has another order, and every test other wrong meanings", () => {
  const words: Word[] = [CLOSE, ...VERBS, ["始まる", "はじまる", "to begin"], ["泊まる", "とまる", "to stay overnight"], ["困る", "こまる", "to be in trouble"], ["曲がる", "まがる", "to turn"]];
  const choices = choicesFor(words);
  const rounds = (tests: number) => Array.from({ length: 6 }, (_, round) => choices(tests, round));
  const sets = Array.from({ length: 6 }, (_, tests) => new Set(rounds(tests).map((meanings) => meanings.sort().join())));
  assert.ok(sets.every((set) => set.size === 1));
  assert.ok(new Set(sets.flatMap((set) => [...set])).size > 1);
  assert.ok(new Set(rounds(0).map((meanings) => meanings.join())).size > 1);
  assert.deepEqual(rounds(0), rounds(0)); // The same question always looks the same.
});
