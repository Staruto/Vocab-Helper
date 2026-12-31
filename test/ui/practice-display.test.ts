import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository, type EntryRow } from "../../src/data/db.js";
import { answerLines, comesBack, missedColumns, practiceStrip, promptLines, questionLayout, resultsLayout, RIGHT_COLOR, WRONG_COLOR } from "../../src/ui/display/practice-display.js";
import type { EntrySpan } from "../../src/ui/display/entry-rows.js";
import { displayWidth } from "../../src/ui/text-layout.js";
import { ACCENT_COLOR, TABLE_LINE_COLOR } from "../../src/ui/theme.js";

const text = (spans: EntrySpan[]): string => spans.map((span) => span.text).join("");
const colors = (spans: EntrySpan[]): Array<string | undefined> => spans.map((span) => span.color);

test("the progress line has a segment for every word, and shares cells only when there are more words than cells", () => {
  const short = practiceStrip([true, false, null, null], 2, 40);
  assert.equal(text(short), "━━━ ━━━ ━━━ ━━━");
  assert.deepEqual(colors(short), [RIGHT_COLOR, WRONG_COLOR, ACCENT_COLOR, TABLE_LINE_COLOR]);

  for (const [count, segment] of [[10, "━━━"], [13, "━━"], [20, "━"]] as const) {
    const strip = practiceStrip(Array<null>(count).fill(null), -1, 40);
    assert.equal(text(strip), Array(count).fill(segment).join(" "));
    assert.ok(displayWidth(text(strip)) <= 40);
  }
  assert.equal(text(practiceStrip(Array<null>(30).fill(null), 0, 40)), "━".repeat(30));

  // Every cell stands for two words: a mistake shows first, then a word without an answer.
  const shared = practiceStrip([true, true, true, false, true, null, null, null], 6, 4);
  assert.deepEqual([text(shared), colors(shared)], ["━━━━", [RIGHT_COLOR, WRONG_COLOR, TABLE_LINE_COLOR, ACCENT_COLOR]]);
});

test("a question fits every terminal, and keeps the rows of its answer free", () => {
  const usedRows = ({ topRows, compact, gaps, promptRows, answerRows, hintRows }: ReturnType<typeof questionLayout>) =>
    topRows + (compact ? 7 : 8) + Object.values(gaps).reduce((sum, rows) => sum + rows, 0) + promptRows + answerRows + hintRows;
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
});

test("a long meaning wraps, and is marked where it is cut", () => {
  const meaning = "one two three four five six seven";
  assert.deepEqual(promptLines(meaning, 14, 5).map(text), ["one two three", "four five six", "seven"]);
  assert.deepEqual(promptLines(meaning, 14, 2).map(text), ["one two three", "four five six…"]);
  assert.deepEqual(promptLines("ドアを閉めるとき", 8, 1).map(text), ["ドアを…"]);
});

function withEntry(meanings: string[], presets: Record<string, string>, run: (lines: (meaningIndex: number, maxRows: number, width?: number) => string[]) => void): void {
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createWorkbook("N4", "日本語", "JP", [
      { position: 1, label: "English", languageCode: "en" }, { position: 2, label: "日本語訳", languageCode: "ja" }, { position: 3, label: "Chinese", languageCode: "zh" },
    ]);
    const attributes = Object.fromEntries(workbook.metadataAttributes.flatMap((field) => field.presetKey && presets[field.presetKey] ? [[field.key, presets[field.presetKey]]] : []));
    const entry: EntryRow = repository.addEntry(workbook.id, "閉まる", meanings[0], meanings, attributes);
    run((meaningIndex, maxRows, width = 60) => answerLines({ workbook, entry, meaningIndex, width, maxRows }).map(text));
  } finally { repository.close(); }
}

test("the answer shows the word, a meaning that was not asked, and an example, as far as the rows go", () => {
  withEntry(["to close", "ひらいていたものが、とじる。", "关上"], { kana: "しまる", example_sentence_2: "ドアが{閉まり}ます。 (The door closes.)", common_collocations: "店が閉まる" }, (lines) => {
    assert.deepEqual(lines(0, 6), ["閉まる   しまる", "ひらいていたものが、とじる。", "ドアが閉まります。", "The door closes."]);
    assert.equal(lines(1, 6)[1], "关上");
    assert.equal(lines(2, 6)[1], "to close");
    assert.deepEqual(lines(0, 3), ["閉まる   しまる", "ドアが閉まります。", "The door closes."]);
    assert.deepEqual(lines(0, 1), ["閉まる   しまる"]);
    // In a narrow column the meaning is cut before the example is.
    assert.deepEqual(lines(0, 5, 16), ["閉まる   しまる", "ひらいていたも…", "ドアが閉まりま", "す。", "The door closes."]);
  });
});

test("the answer of a word without examples shows its collocations, and leaves out what is empty", () => {
  withEntry(["to close", "", ""], { common_collocations: "店が閉まる(the shop closes); ドアが閉まる" }, (lines) => {
    assert.deepEqual(lines(0, 6), ["閉まる", "店が閉まる · ドアが閉まる"]);
    assert.deepEqual(lines(1, 6), ["閉まる", "to close", "店が閉まる · ドアが閉まる"]);
  });
  withEntry(["", "", ""], {}, (lines) => assert.deepEqual(lines(0, 6), ["閉まる"]));
});

test("the results fit every terminal, and leave a row for the scroll mark only when words are left out", () => {
  for (let rows = 14; rows <= 60; rows++) {
    for (const missed of [0, 1, 4, 5, 15, 40]) {
      const { topRows, gap, viewport } = resultsLayout(rows, missed);
      const wordRows = missed === 0 ? 1 : viewport + 1 + (viewport < missed ? 1 : 0); // With the heading, or the text that says there are none.
      assert.ok(topRows + 7 + gap * 4 + wordRows <= rows - 1, `${rows} rows, ${missed} missed words`);
      assert.ok(viewport === missed || (viewport >= 1 && viewport < missed));
    }
  }
  assert.equal(resultsLayout(14, 5).viewport, 5);
  assert.equal(resultsLayout(14, 6).viewport, 4);
});

test("the columns of the missed words fill the width, with a reading column when a word has one and it fits", () => {
  for (const width of [36, 76, 92]) {
    const columns = missedColumns(["閉まる", "ドアを閉めておく"], ["しまる", ""], width);
    assert.equal(3 + columns.word + columns.reading + columns.meaning + 2 + columns.nextTest, width);
    assert.ok(columns.word >= 12 && columns.meaning >= 8);
    assert.equal(columns.reading > 0, width > 60);
  }
  assert.equal(missedColumns(["word"], [""], 92).reading, 0);
});

test("a missed word says in how many days it comes back", () => {
  assert.deepEqual(["2027-01-01", "2027-01-02", "2027-01-08", null].map((day) => comesBack(day, "2027-01-01")), ["today", "tomorrow", "in 7 days", "today"]);
});
