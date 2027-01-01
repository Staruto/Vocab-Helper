import assert from "node:assert/strict";
import test from "node:test";
import type { VocabularyRepository } from "../../src/data/db.js";
import { ENTER, ESC, RIGHT, UP, withTui } from "../support/tui.js";

const CTRL_R = "\x12"; const DELETE = "\x1b[3~";

function seed(repository: VocabularyRepository): void {
  const n5 = repository.createWorkbook("Japanese N5", "Word", "JP");
  const n4 = repository.createWorkbook("Japanese N4", "Word", "JP");
  const english = repository.createWorkbook("English", "Word", "EN");
  repository.addEntry(n4.id, "年上", "older");
  repository.addEntry(n4.id, "会議", "meeting");
  const library = repository.addEntry(n5.id, "図書館", "library");
  repository.addEntry(n5.id, "本", "book in a library");
  repository.addEntry(english.id, "library", "a place with books");
  repository.completePracticeSession(n5.id, [{ entryId: library.id, answers: [true] }], "2026-12-01");
  repository.setCurrentWorkbookId(n4.id);
}

test("Tab adds the other workbooks of the same language to a search, and their words open from the list", { timeout: 60_000 }, () => withTui(30, seed, async ({ key }) => {
  assert.doesNotMatch(await key(ENTER, /Page 1\/1/), /Tab/);
  assert.match(await key(UP, /Esc leave search/), /↓ commands · Tab other workbooks · Esc leave search/);
  let page = await key("library", /2 matches in Japanese N5/);
  assert.match(page, /│ ID +│[\s\S]*No word matches “library”\.[\s\S]*0 of 2 match/);
  assert.match(page, /↓ commands · Tab other workbooks · Esc clear search$/);
  page = await key("\t", /None in this workbook, 2 in Japanese N5/);
  assert.match(page, /│ Workbook +│ Word +│[\s\S]*│ Japanese N5 +│ 図書館 +│ library [\s\S]*│ Japanese N5 +│ 本 +│ book in a library/);
  assert.match(page, /2 of 4 match/);
  assert.match(page, /Tab only this workbook · Esc clear search$/);

  assert.match(await key(ENTER, /Enter details/), /Ctrl\+R review soon/);
  assert.match(await key(CTRL_R, /図書館 marked △/), /│ Japanese N5 +│ 図書館 △ +│ library /);
  page = await key(ENTER, /Ctrl\+E edit/);
  assert.match(page, /図書館 {2}Japanese N5 +本 →/); // The title names the other workbook, like a linked word.
  await key(RIGHT, /← 図書館 +本 {2}Japanese N5/);
  page = await key(ESC, /None in this workbook, 2 in Japanese N5/); // Back in the same search of N4.
  assert.match(page, /^ +Japanese N4 /);
  assert.match(page, /Enter details/);

  await key("/edit", /> \/edit/);
  await key(ENTER, /Esc\/Ctrl\+S exit/);
  await key(ESC, /Ctrl\+E edit/);
  await key(ESC, /2 in Japanese N5/);
  await key(DELETE, /Delete 図書館 and its test history from Japanese N5\?/);
  page = await key("y", /図書館 deleted\./);
  assert.doesNotMatch(page, /│ 図書館/);
  assert.match(page, /│ 本 /);

  page = await key("\t", /1 match in Japanese N5/); // Without the other workbooks no row is left to select.
  assert.match(page, /No word matches “library”\.[\s\S]*Tab other workbooks/);
  await key("\t", /None in this workbook, 1 in Japanese N5/);
  page = await key(ESC, /2 words · oldest first/); // The next search starts in this workbook again.
  assert.match(page, /│ ID +│/);
  await key("会議", /1 of 2 matches/);
  assert.match(await key("室", /No match in Japanese N5 either/), /↓ commands · Esc clear search$/);
}, 120));

test("matches of this workbook come first, and a command can start the search", { timeout: 60_000 }, () => withTui(14, (repository) => {
  seed(repository);
  repository.addEntry(repository.getCurrentWorkbookId()!, "図書室", "library room");
}, async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/search library", /library/);
  let page = await key(ENTER, /1 of 3 matches/);
  assert.match(page, /Tab other/); // A short terminal has no row for the note, so the key is the sign.
  page = await key("\t", /3 of 5 match/);
  assert.match(page, /Japanese N4 +│ 図書室/);
  await key(UP, /Enter first result/);
  await key(ENTER, /Del delete/);
  assert.match(await key(RIGHT, /Page 2\/3/), /Japanese N5 +│ 図書館/);
  assert.match(await key(ESC, /3 words/), /│ ID +│/);
}, 100));

test("a workbook without others of its language searches only itself", { timeout: 30_000 }, () => withTui(30, (repository) => {
  seed(repository);
  repository.setCurrentWorkbookId(repository.listWorkbooks().find(({ name }) => name === "English")!.id);
}, async ({ key, pieces }) => {
  await key(ENTER, /Page 1\/1/);
  assert.match(await key(UP, /Esc leave search/), /↓ commands · Esc leave search$/);
  const page = await key("図書館", /0 of 1 match/);
  assert.doesNotMatch(page, /Japanese N5|Tab/);
  assert.match(await pieces(["\t", "!"], /図書館!/), /│ ID +│/);
}));
