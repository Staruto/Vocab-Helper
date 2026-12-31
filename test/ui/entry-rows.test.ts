import assert from "node:assert/strict";
import test from "node:test";
import { VocabularyRepository, type EntryRow } from "../../src/data/db.js";
import type { TypeResult } from "../../src/domain/questions.js";
import { buildEntryPage, reviewSpans, type EntryPage } from "../../src/ui/display/entry-rows.js";
import { namedWords } from "../../src/ui/display/related-word-rows.js";
import { displayWidth } from "../../src/ui/text-layout.js";

const lines = (page: EntryPage): string[] => page.rows.map((row) => row.map(({ text }) => text).join("").trimEnd());

/** Two Japanese workbooks and an English one. Words are added with the values of preset fields. */
function withWords(run: (words: { add(book: "N4" | "N5" | "English", vocabulary: string, meaning: string, presets?: Record<string, string>): EntryRow; page(entry: EntryRow, width?: number): EntryPage; repository: VocabularyRepository }) => void): void {
  const repository = new VocabularyRepository(":memory:");
  try {
    const books = { N4: repository.createWorkbook("N4", "日本語", "JP"), N5: repository.createWorkbook("N5", "日本語", "JP"), English: repository.createWorkbook("English", "Word", "EN") };
    run({
      repository,
      add(book, vocabulary, meaning, presets = {}) {
        const attributes = Object.fromEntries(books[book].metadataAttributes.flatMap((field) => field.presetKey && presets[field.presetKey] ? [[field.key, presets[field.presetKey]]] : []));
        return repository.addEntry(books[book].id, vocabulary, meaning, undefined, attributes);
      },
      page(entry, width = 100) {
        const workbook = repository.getWorkbook(entry.workbookId)!;
        return buildEntryPage({ workbook, entry, tagTypes: repository.listTagTypes(workbook.id).map((type) => ({ ...type, visible: true })), related: repository.listRelatedEntries(entry.id, namedWords(workbook, entry)), width });
      },
    });
  } finally { repository.close(); }
}

test("a page groups what belongs together and leaves out empty fields", () => withWords(({ add, page, repository }) => {
  const added = add("N4", "閉まる", "to close", {
    kana: "しまる", example_sentence_1: "ドアが{閉まり}ます。 (The door closes.)", example_sentence_3: "九時に閉まる。",
    common_collocations: "ドアが閉まる(the door closes); 店が閉まる(the shop closes, or goes out of business)", similar_words: "{閉じる}(とじる, to shut); {終わる}",
  });
  const [partOfSpeech] = repository.listTagTypes(added.workbookId);
  const verb = partOfSpeech.tags.find((tag) => tag.name === "動詞 (自動詞)")!;
  const entry = repository.updateEntry(added.id, "閉まる", "to close", undefined, added.attributes, [verb.id]);
  assert.deepEqual(lines(page(entry)), [
    "読み方 (kana)         しまる   [動詞 (自動詞)]", "",
    "Primary Meaning       to close", "",
    "Examples              1  ドアが閉まります。",
    "                         The door closes.",
    "                      3  九時に閉まる。", "", // The number is the key that plays it.
    "Common Collocations   ドアが閉まる   the door closes",
    "                      店が閉まる     the shop closes, or goes out of business", "",
    "Similar Words         閉じる  とじる  to shut",
    "                      終わる", "",
    "Review                New · not tested yet",
  ]);
  const spans = page(entry).rows.flat();
  assert.deepEqual(spans.filter(({ bold }) => bold).map(({ text }) => text), ["to close", "閉まり", "閉まる", "閉じる", "終わる"]);
  for (const translation of ["The door closes.", "the door closes"]) assert.equal(spans.find(({ text }) => text === translation)?.italic, true);
}));

test("a word written in kana has no reading line, and custom fields keep their own", () => withWords(({ add, page, repository }) => {
  const entry = add("N5", "コーヒー", "coffee", { kana: "こーひー" });
  assert.deepEqual(lines(page(entry)).slice(0, 2), ["Primary Meaning   coffee", ""]);
  const workbook = repository.getWorkbook(entry.workbookId)!;
  const custom = { key: "origin", role: "optional" as const, label: "Origin", languageCode: null, required: false, visible: false, displayOrder: 99, active: true };
  const built = buildEntryPage({ workbook: { ...workbook, metadataAttributes: [...workbook.metadataAttributes, custom] }, entry: { ...entry, attributes: { ...entry.attributes, origin: "Dutch" } }, tagTypes: [], related: [], width: 80 });
  assert.ok(lines(built).includes("Origin            Dutch"));
}));

test("a verb pair shows both verbs on both pages, also when only one names the other", () => withWords(({ add, page }) => {
  const close = add("N5", "閉める", "to close something", { kana: "しめる", common_collocations: "ドアを閉める(to close the door)、店" });
  const shut = add("N4", "閉まる", "to be closed", { kana: "しまる", verb_pair: "{閉める}(他動詞, to close it: 窓を閉める)", common_collocations: "よく閉まる(to close well)" });
  const pair = (entry: EntryRow) => { const all = lines(page(entry)); const first = all.findIndex((line) => line.startsWith("Verb Pair")); return all.slice(first, first + 2).map((line) => line.replace("Verb Pair", "").trim()); };
  assert.deepEqual(pair(shut), ["自  閉まる  しまる  this word    よく閉まる", "他  閉める  しめる  to close it  窓を閉める"]);
  assert.deepEqual(pair(close), ["他  閉める  しめる  this word     ドアを閉める", "自  閉まる  しまる  to be closed  よく閉まる"]);
  assert.deepEqual(page(shut).links.map(({ id }) => id), [close.id]);
  assert.deepEqual(page(close).links.map(({ id }) => id), [shut.id]);
}));

test("a pair that already lists this word does not list it twice, and another spelling still opens", () => withWords(({ add, page }) => {
  const both = add("N4", "開く", "to open", { verb_pair: "{開く}(intransitive), {開ける}(transitive)" });
  assert.equal(lines(page(both)).filter((line) => line.includes("開く")).length, 1);
  const lost = add("N4", "なくなる", "to disappear", { verb_pair: "{無くす}(なくす, 他動詞, to lose: 鍵を無くす)" });
  const lose = add("N5", "なくす", "to lose", { kana: "なくす", verb_pair: "{なくなる}(自動詞, to disappear)" });
  assert.deepEqual(page(lost).links.map(({ id }) => id), [lose.id]);
  assert.equal(lines(page(lost)).filter((line) => line.includes("なくす")).length, 1);
}));

test("related words link to workbooks of the same language only, and to the open workbook first", () => withWords(({ add, page }) => {
  const entry = add("N4", "消す", "to erase", { similar_words: "{止める}(to stop) {defer}" });
  const elsewhere = add("N5", "止める", "to stop", { kana: "とめる" });
  add("English", "defer", "to put off");
  assert.deepEqual(page(entry).links.map(({ id }) => id), [elsewhere.id]);
  assert.ok(lines(page(entry)).some((line) => line.endsWith("止める  とめる  to stop"))); // The reading comes from the word's own entry.
  const here = add("N4", "止める", "to stop");
  assert.deepEqual(page(entry).links.map(({ id }) => id), [here.id]);
}));

test("a reading decides which entry of the same spelling opens", () => withWords(({ add, page }) => {
  const minutes = add("N5", "十分", "ten minutes", { kana: "じゅっぷん", similar_words: "{十分}(じゅうぶん, enough)" });
  const enough = add("N5", "十分", "enough", { kana: "じゅうぶん" });
  const targets = (similar_words: string) => page(add("N4", "完全", "perfect", { similar_words })).links.map(({ id }) => id);
  assert.deepEqual(targets("{十分}(じゅうぶん, enough)"), [enough.id]);
  assert.deepEqual(targets("{十分}(enough)"), [minutes.id]); // Without a reading, the first one opens.
  assert.deepEqual(targets("{十分}(じっぷん, ten minutes)"), []);
  assert.deepEqual(page(minutes).links.map(({ id }) => id), [enough.id]);
  const empty = add("N4", "空く", "to become empty", { kana: "あく / すく" });
  const unread = add("N4", "開く", "to open");
  assert.deepEqual(targets("{空く}(すく, to get empty) {開く}(ひらく, to open)"), [empty.id, unread.id]);
}));

test("a verb pair keeps verbs of the same spelling apart by their reading", () => withWords(({ add, page }) => {
  const stop = add("N5", "止める", "to stop something", { kana: "とめる" });
  add("N4", "止む", "to cease", { kana: "やむ", verb_pair: "{止める}(やめる, 他動詞, to quit)" });
  const halt = add("N4", "止まる", "to come to a stop", { kana: "とまる", verb_pair: "{止める}(とめる, 他動詞, to stop it)" });
  assert.deepEqual(page(stop).links.map(({ id }) => id), [halt.id]);
  assert.deepEqual(page(halt).links.map(({ id }) => id), [stop.id]);
}));

test("collocations take one row each, and a translation without room beside its phrase goes below", () => withWords(({ add, page }) => {
  const entry = add("N4", "下げる", "to lower", { common_collocations: "頭を下げる(to bow)、値段を下げる" });
  const rows = (width: number) => { const all = lines(page(entry, width)); const first = all.findIndex((line) => line.startsWith("Common Coll")); return all.slice(first, all.indexOf("", first)); };
  assert.deepEqual(rows(100), ["Common Collocations   頭を下げる     to bow", "                      値段を下げる"]);
  assert.deepEqual(rows(50), ["Common Collocations 頭を下げる", "                       to bow", "                    値段を下げる"]);
}));

test("text in another format is shown as it was written", () => withWords(({ add, page }) => {
  const entry = add("N4", "消す", "to erase", { similar_words: "{止める} or 切る", verb_pair: "消える" });
  const all = lines(page(entry));
  assert.ok(all.includes("Similar Words     {止める} or 切る"));
  assert.ok(all.includes("Verb Pair         消える"));
}));

test("every row fits the width, however narrow", () => withWords(({ add, page }) => {
  const entry = add("N4", "閉まる", "to close, as a door does by itself", {
    kana: "しまる", example_sentence_1: "電車のドアが閉まりますので、ご注意ください。(Please be careful, the doors are closing.)",
    verb_pair: "{閉める}(しめる, 他動詞, to close something: ドアを閉める)", similar_words: "{閉じる}(とじる, to close things like eyes, books, and mouths)", common_collocations: "ドアが閉まる(the door closes by itself, without anyone touching it)、店が閉まる",
  });
  for (const width of [20, 34, 60, 80, 178]) for (const line of lines(page(entry, width))) assert.ok(displayWidth(line) <= width, `${width}: ${line}`);
}));

test("the review line tells the tier, the next test, and the streak", () => {
  const text = (entry: Partial<EntryRow>, longerWaits = false) => reviewSpans({ tier: "green", starred: false, reviewSoon: false, correctStreak: 1, lastTested: "2026-12-25", nextTestDeadline: "2027-01-09", ...entry }, longerWaits, "2026-12-31").map((span) => span.text).join("");
  assert.equal(text({}), "Green · next test Jan 9, in 9 days · 1 right in a row · last tested Dec 25");
  assert.equal(text({ nextTestDeadline: "2027-01-01", starred: true }), "Green ★ · next test Jan 1, in 1 day · 1 right in a row · last tested Dec 25");
  assert.equal(text({ nextTestDeadline: "2026-12-31", reviewSoon: true, correctStreak: 3 }), "Green △ · due today · 3 right in a row, consider a star · last tested Dec 25");
  assert.equal(text({ nextTestDeadline: "2026-12-05", correctStreak: 5 }), "Green · due since Dec 5 · 5 right in a row, you know this well, star it · last tested Dec 25");
  assert.equal(text({ correctStreak: 5 }, true), "Green · next test Jan 9, in 9 days · 5 right in a row, you know this well · last tested Dec 25");
  assert.equal(text({ tier: "yellow", correctStreak: 0, lastTested: "2025-03-01", nextTestDeadline: "2025-03-08" }), "Yellow · due since Mar 8, 2025 · last tested Mar 1, 2025");
  assert.equal(text({ tier: "gray", correctStreak: 0, lastTested: null, nextTestDeadline: null }), "New · not tested yet");
});

test("a tested word shows its last result in each type, when there are several", () => withWords(({ add, repository }) => {
  const { id, workbookId } = add("N4", "閉まる", "to close");
  const workbook = repository.getWorkbook(workbookId)!;
  const types: TypeResult[] = [{ type: "meaning", right: true }, { type: "sentence", right: null }];
  const build = (shown: TypeResult[] | undefined) => buildEntryPage({ workbook, entry: repository.getEntry(id)!, tagTypes: [], related: [], types: shown, width: 100 });
  assert.doesNotMatch(lines(build(types)).join("\n"), /Test types/); // The word is new.
  repository.completePracticeSession(workbookId, [{ entryId: id, answers: [true] }], "2026-10-20");
  assert.equal(lines(build(types)).at(-1), "Test types        Meaning ✓ · Sentence not yet");
  assert.equal(lines(build([types[0], { type: "sentence", right: false }])).at(-1), "Test types        Meaning ✓ · Sentence ✗");
  for (const shown of [undefined, types.slice(0, 1)]) assert.doesNotMatch(lines(build(shown)).join("\n"), /Test types/);
}));
