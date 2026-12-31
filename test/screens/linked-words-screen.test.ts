import assert from "node:assert/strict";
import test from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import { ENTER, ESC, RIGHT, withTui } from "../support/tui.js";

const SHIFT_TAB = "\x1b[Z";

/** 閉まる and 終わる are in N4; 閉める, which 閉まる names, is in N5. */
function seed(repository: VocabularyRepository): void {
  const n4 = repository.createWorkbook("N4", "日本語", "JP");
  const n5 = repository.createWorkbook("N5", "日本語", "JP");
  const attributes = (values: Record<string, string>) => Object.fromEntries(n4.metadataAttributes.flatMap((field) => field.presetKey && values[field.presetKey] ? [[field.key, values[field.presetKey]]] : []));
  repository.addEntry(n4.id, "閉まる", "to be closed", undefined, attributes({
    verb_pair: "{閉める}(しめる, 他動詞, to close it: 窓を閉める)", similar_words: "{終わる}(おわる, to end); {閉じる}(とじる, to shut)",
    ...Object.fromEntries([1, 2, 3, 4, 5].map((number) => [`example_sentence_${number}`, "店が閉まる。 (The shop closes.)"])),
  }));
  repository.addEntry(n4.id, "終わる", "to end");
  repository.addEntry(n5.id, "閉める", "to close");
  repository.addEntry(n5.id, "窓", "window");
  repository.setCurrentWorkbookId(n4.id);
}

test("Tab selects a linked word, Enter opens it, and Esc returns the same way", { timeout: 30_000 }, () => withTui(40, seed, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/view 1", /view 1/);
  assert.match(await key(ENTER, /Tab linked words/), /←→ words · Tab linked words · Ctrl\+E edit · Esc back$/);
  await key("\t", /Tab next link · Enter open 閉める/);
  await key("\t", /Enter open 終わる/);
  await key("\t", /Enter open 閉める/); // 閉じる is in no workbook, so the first link comes again.
  await key(SHIFT_TAB, /Enter open 終わる/);
  await key(SHIFT_TAB, /Enter open 閉める/);
  const opened = await key(ENTER, /Esc back to 閉まる/);
  assert.match(opened, /← +閉める {2}N5 +窓 →/); // The title names the other workbook.
  assert.match(opened, /Verb Pair +他 {2}閉める/);
  await key(RIGHT, /← 閉める +窓 {2}N5 +→/);
  assert.match(await key(ESC, /← +閉まる +終わる →/), /Esc back$/);
  // The way back over the same two words does not get longer.
  await key("\t", /Enter open 閉める/);
  await key(ENTER, /Esc back to 閉まる/);
  await key("\t", /Enter open 閉まる/);
  assert.match(await key(ENTER, /← +閉まる +終わる →/), /Esc back$/);
  await key("\t", /Enter open 閉める/);
  await key("\t", /Enter open 終わる/);
  assert.doesNotMatch(await key(ENTER, /Esc back to 閉まる/), /N4|N5/);
  await key(ESC, /Tab linked words/);
  assert.match(await key(ESC, /Page 1\/1/), /N4/);
}));

test("a selected link scrolls into view, and practice shows related words without links", { timeout: 30_000 }, () => withTui(14, seed, async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/view 1", /view 1/);
  assert.doesNotMatch(await key(ENTER, /↑↓ scroll/), /to close it/);
  assert.match(await key("\t", /Enter open/), /to close it/);
  assert.match(await key("\t", /to end/), /more above/);
  await key(ESC, /Page 1\//);
  await key("/test 2", /test 2/);
  await key(ENTER, /Question 1\/2/);
  await key("wrong", /wrong/);
  await key(ENTER, /Incorrect!/);
  assert.doesNotMatch(await key(ENTER, /Enter\/Esc back/), /Tab/);
  await key(ENTER, /Question 2\/2/);
}));

test("a word that two workbooks have opens its other copy and comes back", { timeout: 30_000 }, () => withTui(40, (repository) => {
  const n4 = repository.createWorkbook("N4", "日本語", "JP");
  repository.addEntry(n4.id, "会議", "conference");
  repository.addEntry(repository.createWorkbook("N5", "日本語", "JP").id, "会議", "meeting");
  repository.setCurrentWorkbookId(n4.id);
}, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/view 1", /view 1/);
  assert.match(await key(ENTER, /Tab linked words/), /Also In +N5 +meeting/);
  await key("\t", /Enter open in N5/);
  assert.match(await key(ENTER, /Esc back to 会議/), /会議 {2}N5[\s\S]*Also In +N4 +conference/);
  await key("\t", /Enter open in N4/);
  assert.match(await key(ENTER, /Also In +N5/), /Esc back$/); // Going to the copy that led here goes back to it.
}));
