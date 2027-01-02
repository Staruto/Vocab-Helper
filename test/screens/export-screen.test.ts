import assert from "node:assert/strict";
import { existsSync, readdirSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { ENTER, UP, withTui } from "../support/tui.js";

/** Writes to a file instead of the clipboard, which belongs to whoever runs the tests. The word "locked" cannot be copied. */
const fakeClipboard = `
  const { Clipboard } = await import(${JSON.stringify(new URL("../../src/state/clipboard.ts", import.meta.url).href)});
  const { writeFileSync } = await import("node:fs");
  Clipboard.prototype.write = async (text) => {
    if (text.includes("locked")) throw new Error("Windows did not take the text. Try again.");
    writeFileSync(process.env.LOCALAPPDATA + "/copied.txt", text);
  };
`;

test("/export copies the selected word, or one by its ID, in the import format of its own workbook", { timeout: 30_000 }, async () => {
  await withTui(30, (repository) => {
    const other = repository.createWorkbook("N5", "Word", "JP", [{ position: 1, label: "Sense", languageCode: null }]);
    repository.addEntry(other.id, "閉店", "closing a shop");
    const workbook = repository.createWorkbook("N4", "Japanese", "JP", [{ position: 1, label: "English", languageCode: null }]);
    repository.addEntry(workbook.id, "locked", "x");
    repository.addEntry(workbook.id, "閉める", "to close: shut");
    repository.setCurrentWorkbookId(workbook.id);
  }, async ({ directory, key }) => {
    const file = join(directory, "copied.txt");
    const copied = () => { const text = readFileSync(file, "utf8"); rmSync(file); return text; };
    await key(ENTER, /Page 1\/1/);
    assert.match(await key("/exp", /\/export/), /Copy the selected word/);
    await key(ENTER, /Choose a word in the list first, or type its ID or all here/);
    await key("99", /\/export 99/);
    await key(ENTER, /Entry #99 was not found/);
    assert.equal(existsSync(file), false);

    await key("\x1b", /Esc menu/);
    await key(UP, /Esc leave search/);
    await key(UP, /Enter details/);
    await key("/export", /\/export/);
    // The word stays selected, so the next key acts on it again.
    assert.match(await key(ENTER, /閉める copied\. Paste it into \/add, \/import paste, or another app\./), /Enter details/);
    assert.equal(copied(), "Japanese: 閉める\nEnglish: to close: shut");

    assert.doesNotMatch(await key(UP, /locked/), /copied/);
    await key("/export", /\/export/);
    await key(ENTER, /Could not copy locked: Windows did not take the text\. Try again\./);

    await key("/search 閉", /\/search 閉/);
    await key(ENTER, /1 more match in N5/);
    await key("\t", /閉店/);
    await key("/export 1", /\/export 1/);
    await key(ENTER, /閉店 copied/);
    assert.equal(copied(), "Word: 閉店\nSense: closing a shop");
  }, 100, fakeClipboard);
});

test("/export all saves the whole workbook to a file that /import reads back without changes", { timeout: 30_000 }, async () => {
  await withTui(30, (repository) => {
    const workbook = repository.createWorkbook("N5", "Japanese", "JP", [{ position: 1, label: "English", languageCode: null }]);
    repository.addEntry(workbook.id, "十分", "ten minutes", ["ten minutes"], { kana: "じゅっぷん" });
    repository.addEntry(workbook.id, "十分", "enough", ["enough"], { kana: "じゅうぶん", example_sentence_1: "もう{十分}です。" }, [repository.listTagTypes(workbook.id)[0].tags.find(({ name }) => name === "名詞")!.id]);
    repository.setWorkbookListOrder(workbook.id, "add_desc");
  }, async ({ directory, key }) => {
    await key(ENTER, /Page 1\/1/);
    await key("/export everything", /\/export everything/);
    await key(ENTER, /Usage: \/export \[ID\], or \/export all \[file\]/);
    await key("\x1b", /Esc menu/);

    await key("/export all", /\/export all/);
    assert.match(await key(ENTER, /2 words saved to/), /Esc menu/);
    const [name] = readdirSync(directory).filter((file) => /^N5 \d{4}-\d{2}-\d{2}\.txt$/.test(file));
    // Oldest first, although the list shows the newest first.
    assert.equal(readFileSync(join(directory, name), "utf8"), "Japanese: 十分\nEnglish: ten minutes\n読み方 (kana): じゅっぷん\n\nJapanese: 十分\nEnglish: enough\n読み方 (kana): じゅうぶん\nExample Sentence 1: もう{十分}です。\nPart of Speech: 名詞\n");

    const file = join(directory, "my words.txt");
    await key(`/export all ${file}`, /my words/);
    await key(ENTER, /2 words saved to/);
    await key(`/export all ${file}`, /my words/);
    // The command stays, so that only the name needs to change.
    assert.match(await key(ENTER, /already exists\. Choose another name/), /> \/export all .*my words\.txt/);
    await key("\x1b", /Esc menu/);

    await key(`/import ${file}`, /my words/);
    assert.match(await key(ENTER, /Unchanged 2/), /New 0[\s\S]*Changed 0/);
  }, 120, "process.env.HOME = process.env.USERPROFILE = process.env.LOCALAPPDATA;");
});
