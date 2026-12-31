import assert from "node:assert/strict";
import { join } from "node:path";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { DOWN, ENTER, ESC, withTui } from "../support/tui.js";

const CTRL_S = "\x13"; const CTRL_T = "\x14"; const CTRL_U = "\x15";
const options = { timeout: 60_000 };

test("a whole word can be pasted over the fields of /add and /edit", options, () => withTui(40, (repository) => {
  const workbook = repository.createWorkbook("Paste", "Word", "EN");
  repository.addEntry(workbook.id, "old", "stale", ["stale"], { example_sentence_1: "An {old} one. (note)", example_sentence_2: "Gone soon." });
}, async ({ key, directory }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/add", /\/add/);
  let text = await key(ENTER, /New Vocabulary/);
  assert.match(text, /1 +Word: +│[\s\S]*Example Sentence 5: +│/);
  text = await key("Word: near\r\nExample Sentence 1: It is {near}.\r\nPrimary Meaning: not far\r\n", /3 fields filled in\./);
  assert.match(text, /1 +Word: near +│ +near *\n +2 +Example Sentence 1: It is \{near\}\. +│ *\n +3 +Primary Meaning: not far +│ +Primary Meaning +not far/);
  assert.match(text, /│ +Examples +1 +It is near\./); // The preview shows what the page will look like.
  assert.doesNotMatch(text, /Example Sentence 5|Word: *Word/);
  await key(CTRL_T, /Example Sentence 5/);
  await key(CTRL_S, /3 fields filled in[\s\S]*> Save Changes/);
  await key(ENTER, /Ctrl\+E edit/);
  await key(ESC, /Page 1\/1/);

  await key("/edit 1", /\/edit 1/);
  await key(ENTER, /Edit - old/);
  text = await key("Primary Meaning: aged", /Changes Primary Meaning\./); // One field goes to its own line, wherever the caret is.
  assert.match(text, /1 +Word: old/);
}, 130));

test("a paste that arrives in pieces is still one paste, and shows what it clears", options, () => withTui(40, (repository) => {
  repository.addEntry(repository.createWorkbook("Paste", "Word", "EN").id, "old", "stale", ["stale"], { example_sentence_1: "First.", example_sentence_2: "Gone soon." });
}, async ({ key, pieces, directory }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/edit 1", /\/edit 1/);
  await key(ENTER, /Edit - old/);
  const text = await pieces(["Wo", "rd: old\r", "\nPrimary Mea", "ning: new", "\r", "\n", "Example Sentence 1: First."], /Clears Example Sentence 2\. Changes Primary Meaning\./);
  assert.match(text, /1 +Word: old *\n +2\* +Primary Meaning: new *\n +3 +Example Sentence 1: First\. *\n/);
  assert.doesNotMatch(text, /│/); // A narrow terminal has the text alone.
  await key(CTRL_U, /Paste or type a word here/);
  await key("Word: a\r\rWord: b", /This page takes one word\. Use \/import paste for several\./);
  await key(CTRL_S, /This page takes one word[\s\S]*> Continue Editing/);
  await key(DOWN, /> Save Changes \(Preserve/);
  await key(ENTER, /This page takes one word[\s\S]*exit/); // Refused, with the text still there.
  await key("\x7f\x7f\x7f\x7f\x7f\x7f\x7f\x7f", /Clears Primary Meaning, Example Sentence 1/);
  await key(CTRL_S, /> Save Changes \(Preserve/);
  await key(ENTER, /Ctrl\+E edit/);
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { assert.deepEqual(repository.listEntries(repository.listWorkbooks()[0].id).map(({ vocabulary, meaning }) => [vocabulary, meaning]), [["a", ""]]); } finally { repository.close(); }
}));
