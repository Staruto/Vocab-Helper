import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository, type EntryRow } from "../../src/data/db.js";
import { questionSentences } from "../../src/domain/questions.js";
import { answerLines, answerRows, choiceLines, comesBack, CORRECTED_COLOR, missedColumns, practiceStrip, questionLayout, questionLines, questionRows, resultsLayout, RIGHT_COLOR, stepWords, typeScores, WRONG_COLOR, type QuestionView } from "../../src/ui/display/practice-display.js";
import type { ListeningAnswer, MeaningChoice } from "../../src/domain/listening.js";
import type { EntrySpan } from "../../src/ui/display/entry-rows.js";
import { displayWidth } from "../../src/ui/text-layout.js";
import { ACCENT_COLOR, HIGHLIGHT_COLOR, SELECTED_ROW_COLOR, TABLE_LINE_COLOR } from "../../src/ui/theme.js";
import { meaningQuestion } from "../support/questions.js";

const text = (spans: EntrySpan[]): string => spans.map((span) => span.text).join("");
const colors = (spans: EntrySpan[]): Array<string | undefined> => spans.map((span) => span.color);

test("the progress line has a segment for every word, and shares cells only when there are more words than cells", () => {
  const short = practiceStrip(["right", "wrong", "corrected", null, null], 3, 40);
  assert.equal(text(short), "━━━ ━━━ ━━━ ━━━ ━━━");
  assert.deepEqual(colors(short), [RIGHT_COLOR, WRONG_COLOR, CORRECTED_COLOR, ACCENT_COLOR, TABLE_LINE_COLOR]);
  assert.equal(new Set(colors(short)).size, 5);

  for (const [count, segment] of [[10, "━━━"], [13, "━━"], [20, "━"]] as const) {
    const strip = practiceStrip(Array<null>(count).fill(null), -1, 40);
    assert.equal(text(strip), Array(count).fill(segment).join(" "));
    assert.ok(displayWidth(text(strip)) <= 40);
  }
  assert.equal(text(practiceStrip(Array<null>(30).fill(null), 0, 40)), "━".repeat(30));

  // Every cell stands for two words: a mistake shows first, then a word without an answer, and then a corrected one.
  const shared = practiceStrip(["right", "right", "corrected", "right", "corrected", "wrong", "corrected", null, null, null], 8, 5);
  assert.deepEqual([text(shared), colors(shared)], ["━━━━━", [RIGHT_COLOR, CORRECTED_COLOR, WRONG_COLOR, TABLE_LINE_COLOR, ACCENT_COLOR]]);
});

test("a question fits every terminal, and keeps the rows of its answer free", () => {
  const usedRows = ({ topRows, compact, gaps, promptRows, answerRows, hintRows }: ReturnType<typeof questionLayout>, inputRows = 1) =>
    topRows + (compact ? 6 : 7) + inputRows + Object.values(gaps).reduce((sum, rows) => sum + rows, 0) + promptRows + answerRows + hintRows;
  for (let rows = 14; rows <= 60; rows++) {
    for (let prompt = 1; prompt <= 9; prompt++) {
      for (const hintRows of [1, 2]) {
        const layout = questionLayout(rows, prompt, hintRows);
        assert.ok(usedRows(layout) <= rows - 1, `${rows} rows, ${prompt} prompt rows: ${JSON.stringify(layout)}`);
        assert.ok(layout.answerRows >= 3 || rows < 14);
        assert.ok(layout.promptRows >= Math.min(prompt, 2));
      }
    }
  }
  assert.deepEqual(questionLayout(14, 2, 2), { topRows: 0, compact: true, gaps: { title: 0, progress: 0, kind: 0, beforeAnswer: 0, afterAnswer: 0 }, promptRows: 2, answerRows: 3, hintRows: 1 });
  const tall = questionLayout(48, 2, 1);
  assert.deepEqual([tall.topRows, tall.compact, tall.promptRows, tall.answerRows], [4, false, 3, 6]);
  // A long answer takes free rows at the bottom, and moves nothing above it.
  for (let rows = 14; rows <= 60; rows++) {
    const usual = questionLayout(rows, 2, 2);
    const long = questionLayout(rows, 2, 2, 1, 10);
    assert.ok(usedRows(long) <= rows - 1, `${rows} rows: ${JSON.stringify(long)}`);
    assert.deepEqual({ ...long, answerRows: usual.answerRows }, usual);
    assert.ok(rows < 36 || long.answerRows === 10);
  }
  // Four meanings to choose from take three rows more than a line to type in, which a short terminal takes from the answer.
  for (let rows = 14; rows <= 60; rows++) {
    const layout = questionLayout(rows, 2, 2, 4);
    assert.ok(usedRows(layout, 4) <= rows - 1, `${rows} rows: ${JSON.stringify(layout)}`);
    assert.ok(layout.promptRows >= 1 && layout.answerRows >= Math.min(3, rows - 13));
  }
});

/** Runs a test with the page's view of a word that has these fields. It shows the first meaning until the test changes it. */
function withQuestion(meanings: string[], presets: Record<string, string>, run: (view: QuestionView) => void): void {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createWorkbook("N4", "日本語", "JP", [
      { position: 1, label: "English", languageCode: "en" }, { position: 2, label: "日本語訳", languageCode: "ja" }, { position: 3, label: "Chinese", languageCode: "zh" },
    ]);
    const attributes = Object.fromEntries(workbook.metadataAttributes.flatMap((field) => field.presetKey && presets[field.presetKey] ? [[field.key, presets[field.presetKey]]] : []));
    const entry: EntryRow = repository.addEntry(workbook.id, "閉まる", meanings[0], meanings, attributes);
    run({ workbook, entry, tags: "", sentence: null, meaningIndex: 0, answerShown: false, width: 60 });
  } finally { repository.close(); }
}

function withEntry(meanings: string[], presets: Record<string, string>, run: (lines: (meaningIndex: number, maxRows: number, width?: number) => string[]) => void): void {
  withQuestion(meanings, presets, (view) => run((meaningIndex, maxRows, width = 60) => answerLines({ ...view, meaningIndex, width }, maxRows).map(text)));
}

test("a long meaning wraps, is marked where it is cut, and goes before the tags", () => {
  withQuestion(["one two three four five six seven", "ドアを閉めるとき", ""], {}, (view) => {
    const lines = (maxRows: number, changes: Partial<QuestionView> = {}) => questionLines({ ...view, tags: "[動詞]", width: 14, ...changes }, maxRows).map(text);
    assert.deepEqual(lines(5), ["one two three", "four five six", "seven", "[動詞]"]);
    assert.deepEqual(lines(3), ["one two three", "four five six", "seven"]);
    assert.deepEqual(lines(2), ["one two three", "four five six…"]);
    assert.deepEqual(lines(1, { meaningIndex: 1, width: 8 }), ["ドアを…"]);
  });
});

test("a sentence has a blank for its word until the answer is shown, and keeps the rows for its translation and a meaning", () => {
  withQuestion(["to close", "ひらいていたものが、とじる。", ""], { kana: "しまる", example_sentence_1: "風でドアが{閉まっ}て、びっくりした。 (The door closed in the wind, which surprised me.)" }, (meaning) => {
    const view: QuestionView = { ...meaning, tags: "[動詞]", sentence: questionSentences(meaning.workbook.metadataAttributes, meaning.entry)[0], meaningIndex: null };
    const translation = "The door closed in the wind, which surprised me.";
    const asked = questionLines(view, 5);
    assert.deepEqual(asked.map(text), ["風でドアが______て、びっくりした。", translation]);
    assert.equal(asked[0][1].color, ACCENT_COLOR);
    const answered = questionLines({ ...view, answerShown: true }, 5);
    assert.deepEqual([text(answered[0]), answered[0][1].color], ["風でドアが閉まって、びっくりした。", HIGHLIGHT_COLOR]);
    assert.deepEqual(questionLines({ ...view, meaningIndex: 1 }, 5).map(text), ["風でドアが______て、びっくりした。", translation, "日本語訳: ひらいていたものが、とじる。"]);
    assert.equal(questionRows(view, 20), 3);
    // With two rows, a meaning that was asked for takes the place of the translation.
    assert.deepEqual(questionLines({ ...view, meaningIndex: 0 }, 2).map(text), ["風でドアが______て、びっくりした。", "English: to close"]);
    // In a narrow column the answer needs as many rows as the question keeps free.
    const narrow = { ...view, width: 16 };
    for (const answerShown of [false, true]) assert.ok(questionLines({ ...narrow, meaningIndex: 0, answerShown }, 20).length <= questionRows(narrow, 20));
    assert.deepEqual(answerLines({ ...view, answerShown: true }, 6).map(text), ["閉まる   しまる   [動詞]", "to close", "ひらいていたものが、とじる。"]);
    assert.deepEqual(answerLines({ ...view, meaningIndex: 0, answerShown: true }, 2).map(text), ["閉まる   しまる   [動詞]", "ひらいていたものが、とじる。"]);
  });
  // A meaning that was cut as a hint is there in full after the answer.
  withQuestion(["to close, as a door or a shop does", "", ""], { example_sentence_1: "ドアが{閉まる}。 (It closes.)" }, (meaning) => {
    const view: QuestionView = { ...meaning, sentence: questionSentences(meaning.workbook.metadataAttributes, meaning.entry)[0], meaningIndex: 0, answerShown: true, width: 30 };
    assert.deepEqual(questionLines(view, 5).map(text), ["ドアが閉まる。", "It closes.", "English: to close, as a door …"]);
    assert.deepEqual(answerLines(view, 6).map(text), ["閉まる", "to close, as a door or a shop ", "does"]);
    assert.deepEqual(answerLines({ ...view, width: 60 }, 6).map(text), ["閉まる"]);
  });
});

test("the answer shows the word, a meaning that was not asked, and an example, as far as the rows go", () => {
  withEntry(["to close", "ひらいていたものが、とじる。", "关上"], { kana: "しまる", example_sentence_2: "ドアが{閉まり}ます。 (The door closes.)", common_collocations: "店が閉まる" }, (lines) => {
    assert.deepEqual(lines(0, 6), ["閉まる   しまる", "ひらいていたものが、とじる。", "", "ドアが閉まります。", "The door closes."]);
    // The blank row goes before any text does.
    assert.deepEqual(lines(0, 4), ["閉まる   しまる", "ひらいていたものが、とじる。", "ドアが閉まります。", "The door closes."]);
    assert.equal(lines(1, 6)[1], "关上");
    assert.equal(lines(2, 6)[1], "to close");
    assert.deepEqual(lines(0, 3), ["閉まる   しまる", "ドアが閉まります。", "The door closes."]);
    assert.deepEqual(lines(0, 1), ["閉まる   しまる"]);
    // In a narrow column the meaning is cut before the example is.
    assert.deepEqual(lines(0, 5, 16), ["閉まる   しまる", "ひらいていたも…", "ドアが閉まりま", "す。", "The door closes."]);
  });
});

test("a long answer goes on in the next lines, and is only cut when the page has no rows for it", () => {
  withQuestion(["to close", "ひらいていたものが、とじる。", "关上"], { example_sentence_1: "ドアが{閉まり}ます。 (The door closes by itself. / 门自己关上了。)" }, (question) => {
    const view: QuestionView = { ...question, width: 16 };
    const full = ["閉まる", "ひらいていたもの", "が、とじる。", "", "ドアが閉まりま", "す。", "The door closes ", "by itself. / 门", "自己关上了。"];
    assert.equal(answerRows(view), full.length);
    assert.deepEqual(answerLines(view, full.length).map(text), full);
    assert.deepEqual(answerLines(view, 6).map(text), ["閉まる", "ひらいていたもの", "が、とじる。", "ドアが閉まりま", "す。", "The door closes…"]);
    // Another meaning on the page needs fewer rows, but nothing may move when it changes.
    assert.equal(answerLines({ ...view, meaningIndex: 1 }, 20).length, full.length - 1);
    assert.equal(answerRows({ ...view, meaningIndex: 1 }), full.length);
  });
});

test("the answer of a word without examples shows its collocations, and leaves out what is empty", () => {
  withEntry(["to close", "", ""], { common_collocations: "店が閉まる(the shop closes); ドアが閉まる" }, (lines) => {
    assert.deepEqual(lines(0, 6), ["閉まる", "店が閉まる · ドアが閉まる"]);
    assert.deepEqual(lines(1, 6), ["閉まる", "to close", "", "店が閉まる · ドアが閉まる"]);
  });
  withEntry(["", "", ""], {}, (lines) => assert.deepEqual(lines(0, 6), ["閉まる"]));
});

test("the results fit every terminal, and leave a row for the scroll mark only when words are left out", () => {
  for (let rows = 14; rows <= 60; rows++) {
    for (const missed of [0, 1, 4, 5, 15, 40]) {
      for (const scores of [0, 2]) {
        const { topRows, gap, viewport } = resultsLayout(rows, missed, scores);
        const wordRows = missed === 0 ? 1 : viewport + 1 + (viewport < missed ? 1 : 0); // With the heading, or the text that says there are none.
        assert.ok(topRows + 7 + scores + gap * (scores ? 5 : 4) + wordRows <= rows - 1, `${rows} rows, ${missed} missed words, ${scores} scores`);
        assert.ok(viewport === missed || (viewport >= 1 && viewport < missed));
      }
    }
  }
  assert.equal(resultsLayout(14, 5).viewport, 5);
  assert.equal(resultsLayout(14, 6).viewport, 4);
  assert.equal(resultsLayout(14, 6, 2).viewport, 2); // Two rows go to the scores of the types.
});

test("the results have a score for each type, but not for a single one", () => {
  withQuestion(["to close", "", ""], {}, ({ entry }) => {
    const [first, second, third] = [1, 2, 3].map((id) => meaningQuestion({ ...entry, id }));
    assert.deepEqual(typeScores([first, second], [second]), []);
    const sentence = { ...third, type: "sentence" as const };
    assert.deepEqual(typeScores([first, sentence, second], [second]), [{ type: "meaning", right: 1, total: 2 }, { type: "sentence", right: 1, total: 1 }]);
  });
});

test("the columns of the missed words fill the width, with a reading column when a word has one and it fits", () => {
  for (const width of [36, 76, 92]) {
    for (const types of [[], ["Meaning", "Sentence"]]) {
      const columns = missedColumns(["閉まる", "ドアを閉めておく"], ["しまる", ""], types, width);
      assert.equal(3 + columns.word + columns.reading + columns.meaning + 2 + columns.type + columns.nextTest, width);
      assert.ok(columns.word >= 12 && columns.meaning >= 8);
      assert.equal(columns.reading > 0, width > 60);
      assert.equal(columns.type, types.length && width > 60 ? 10 : 0);
    }
  }
  assert.equal(missedColumns(["word"], [""], [], 92).reading, 0);
});

test("a missed word says in how many days it comes back", () => {
  assert.deepEqual(["2027-01-01", "2027-01-02", "2027-01-08", null].map((day) => comesBack(day, "2027-01-01")), ["today", "tomorrow", "in 7 days", "today"]);
});

test("the number of words goes from one multiple of 5 to the next, within the words there are", () => {
  const steps = (available: number, ...words: number[]) => words.map((count) => [stepWords(count, -1, available), stepWords(count, 1, available)]);
  assert.deepEqual(steps(100, 15, 12, 5, 2), [[10, 20], [10, 15], [5, 10], [2, 5]]);
  assert.deepEqual(steps(17, 15, 17), [[10, 17], [15, 17]]);
  assert.deepEqual(steps(3, 3, 1), [[3, 3], [1, 3]]);
});

test("the meanings to choose from show their words and a verdict after the answer", () => {
  const choices = [[1, "増える", "ふえる", "to increase"], [2, "消える", "きえる", "to disappear; to go out; to fade away"], [3, "タイヤ", "たいや", "tire"]]
    .map(([entryId, vocabulary, kana, meaning]) => ({ entryId, vocabulary, kana, meaning }) as MeaningChoice);
  const lines = (chosen: ListeningAnswer | null, answerShown: boolean, width = 70) => choiceLines(choices, { right: 1, chosen, answerShown, width });
  const shown = (...args: Parameters<typeof lines>) => lines(...args).map((spans) => text(spans).trimEnd());

  assert.deepEqual(shown(null, false), ["    1  to increase", "    2  to disappear; to go out; to fade away", "    3  tire", "    0  I don't know"]);
  assert.deepEqual(shown(null, false, 30)[1], "    2  to disappear; to go ou…");
  const selected = lines(3, false)[2];
  assert.equal(text(selected), "  > 3  tire".padEnd(70));
  assert.equal(selected[0].background, SELECTED_ROW_COLOR);
  assert.equal(shown("unknown", false)[3], "  > 0  I don't know");

  assert.deepEqual(shown(1, true, 120), [
    "    1  to increase                            増える  ふえる  Correct!",
    "    2  to disappear; to go out; to fade away  消える  きえる",
    "    3  tire                                   タイヤ", // Its reading says nothing new.
    "    0  I don't know",
  ]);
  const verdicts = (chosen: ListeningAnswer) => lines(chosen, true).slice(0, 3).map((spans) => [spans.at(-1)!.text.trim(), spans.at(-1)!.color, spans[1].color]);
  assert.deepEqual(verdicts(2), [["Right answer", RIGHT_COLOR, RIGHT_COLOR], ["Incorrect!", WRONG_COLOR, WRONG_COLOR], ["", WRONG_COLOR, "white"]]);
  assert.deepEqual(verdicts("unknown")[0], ["Missed", WRONG_COLOR, RIGHT_COLOR]);
  // The readings go before a meaning is cut.
  assert.deepEqual([74, 73, 66, 65].map((width) => shown(1, true, width)[1]), [
    "    2  to disappear; to go out; to fade away  消える  きえる",
    "    2  to disappear; to go out; to fade away  消える",
    "    2  to disappear; to go out; to fade away  消える",
    "    2  to disappear; to go out; to fade aw…  消える",
  ]);
  for (let width = 30; width <= 124; width++) for (const spans of [...lines(2, true, width), ...lines("unknown", false, width)]) assert.ok(displayWidth(text(spans)) <= width);
});
