import assert from "node:assert/strict";
import { existsSync, readFileSync, rmSync } from "node:fs";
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
    await key(ENTER, /Choose a word in the list first, or type its ID here/);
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
