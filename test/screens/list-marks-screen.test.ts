import assert from "node:assert/strict";
import test from "node:test";
import { DOWN, ENTER, UP, withTui } from "../support/tui.js";

const CTRL_R = "\x12";
const CTRL_T = "\x14";

test("Ctrl+T and Ctrl+R change the marks of the selected row in the vocabulary list", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Marks");
    const green = repository.addEntry(workbook.id, "green-word", "meaning");
    const yellow = repository.addEntry(workbook.id, "yellow-word", "meaning");
    repository.addEntry(workbook.id, "gray-word", "meaning");
    repository.completePracticeSession(workbook.id, [{ entryId: green.id, answers: [true] }, { entryId: yellow.id, answers: [false, true] }], "2026-10-01");
  }, async ({ key }) => {
    assert.doesNotMatch(await key(ENTER, /Page 1\/1/), /Ctrl\+/);
    // Search, then the last row.
    await key(UP, /\/ for commands/);
    assert.doesNotMatch(await key(UP, /Enter view/), /Ctrl\+/);
    assert.doesNotMatch(await key(CTRL_T, /Only tested words with no errors/), /★/);
    await key(CTRL_R, /Only tested words can be marked/);

    assert.doesNotMatch(await key(UP, /Ctrl\+R review soon \| \/ for commands/), /Ctrl\+T|Only tested/);
    const marked = await key(CTRL_R, /#2 yellow-word △/);
    assert.match(marked, /Marked to review soon\. Next test: \S+, before other words\./);
    assert.match(marked, /Ctrl\+R unmark/);

    assert.doesNotMatch(await key(UP, /Ctrl\+T star \| Ctrl\+R review soon/), /Marked to review soon/);
    const starred = await key(CTRL_T, /#1 green-word ★/);
    assert.match(starred, /Starred\. Next test: 2026-11-30\. A mistake removes the star\./);
    assert.match(starred, /#2 yellow-word △/);
    assert.match(starred, /Ctrl\+T unstar \| \//);
    await key(CTRL_R, /Remove the star before marking/);
    assert.doesNotMatch(await key(CTRL_T, /Star removed\. Next test: 2026-10-16\./), /★/);

    assert.doesNotMatch(await key(DOWN, /Ctrl\+R unmark/), /Star removed/);
    assert.doesNotMatch(await key(CTRL_R, /Mark removed\. Next test: 2026-10-08\./), /△/);
  });
});
