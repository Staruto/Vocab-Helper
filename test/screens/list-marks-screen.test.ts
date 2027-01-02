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
    await key(UP, /Esc leave search/);
    assert.doesNotMatch(await key(UP, /Enter details · Ctrl\+R learn first · Del delete/), /Ctrl\+T/);
    assert.doesNotMatch(await key(CTRL_T, /Only tested words with no errors/), /★/);
    const first = await key(CTRL_R, /#3 +│ gray-word △/);
    assert.match(first, /gray-word marked △\. Tests take it before other new words\./);
    assert.match(first, /Ctrl\+R unmark/);
    assert.doesNotMatch(await key(CTRL_R, /gray-word unmarked\./), /△/);

    assert.doesNotMatch(await key(UP, /Enter details · Ctrl\+R review soon · Del delete · \/ commands/), /Ctrl\+T|unmarked/);
    const marked = await key(CTRL_R, /#2 +│ yellow-word △/);
    assert.match(marked, /yellow-word marked △\. Next test \w+ \d+(, \d+)?, before other reviews\./);
    assert.match(marked, /Ctrl\+R unmark/);

    assert.doesNotMatch(await key(UP, /Ctrl\+T star · Ctrl\+R soon · Del delete/), /marked △/);
    const starred = await key(CTRL_T, /#1 +│ green-word ★/);
    assert.match(starred, /green-word starred ★\. Next test Nov 30(, 2026)?\. A mistake removes the star\./);
    assert.match(starred, /#2 +│ yellow-word △/);
    assert.match(starred, /Ctrl\+T unstar · Del delete · \//);
    await key(CTRL_R, /Remove the star before marking/);
    assert.doesNotMatch(await key(CTRL_T, /green-word unstarred\. Next test Oct 16/), /★/);

    assert.doesNotMatch(await key(DOWN, /Ctrl\+R unmark/), /unstarred/);
    assert.doesNotMatch(await key(CTRL_R, /yellow-word unmarked\. Next test Oct 8/), /△/);
  });
});
