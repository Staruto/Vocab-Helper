import assert from "node:assert/strict";
import test from "node:test";
import { DOWN, ENTER, ESC, LEFT, RIGHT, withTui } from "../support/tui.js";

const CTRL_T = "\x14";

test("Ctrl+T stars a green entry and removes the star in entry details", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Stars");
    const green = repository.addEntry(workbook.id, "green-word", "meaning");
    repository.addEntry(workbook.id, "gray-word", "meaning");
    repository.completePracticeSession(workbook.id, [{ entryId: green.id, answers: [true] }], "2026-10-01");
  }, async ({ key }) => {
    assert.doesNotMatch(await key(ENTER, /Page 1\/1/), /★/);
    await key("/view 1", /\/view 1/);
    assert.match(await key(ENTER, /Tier:\s+Green/), /Ctrl\+T star/);
    const starred = await key(CTRL_T, /Tier:\s+Green ★/);
    assert.match(starred, /Next deadline:\s+2026-11-30/);
    assert.match(starred, /Starred\. Next test: 2026-11-30\. A mistake removes the star\./);
    assert.match(starred, /Ctrl\+T unstar/);
    assert.doesNotMatch(await key(RIGHT, /Tier:\s+Gray/), /Ctrl\+T/);
    assert.match(await key(CTRL_T, /Only tested words with no errors/), /Tier:\s+Gray/);
    assert.match(await key(ESC, /Page 1\/1/), /#1 +│ green-word ★/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Tier:\s+Green ★/);
    assert.match(await key(CTRL_T, /Star removed\./), /Next deadline:\s+2026-10-16/);
  });
});

test("Ctrl+T stars a word during practice, and only a finished session saves it", { timeout: 30_000 }, async () => {
  await withTui(14, (repository) => {
    repository.addEntry(repository.createWorkbook("Stars").id, "word", "meaning");
  }, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    const answerAndStar = async () => {
      await key("/test 1", /\/test 1/);
      await key(ENTER, /Question 1\/1/);
      await key("word", /Answer:.*word/);
      assert.match(await key(ENTER, /Correct!/), /Ctrl\+T star \| Ctrl\+R soon \| Tab view details/);
      assert.match(await key(CTRL_T, /Correct! ★ Starred\. Next test in 60 days/), /Ctrl\+T unstar/);
    };
    await answerAndStar();
    assert.doesNotMatch(await key(ESC, /Page 1\/1/), /★/);
    await answerAndStar();
    assert.match(await key("\t", /Enter \/ Esc back/), /★ Starred\./);
    assert.doesNotMatch(await key(CTRL_T, /Ctrl\+T star/), /★/);
    await key(CTRL_T, /★ Starred\./);
    await key(ENTER, /Final initial-round score: 1\/1/);
    assert.match(await key(ENTER, /Page 1\/1/), /#1 +│ word ★/);
  });
});

test("the Appearance setting hides stars in the list but not in entry details", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Stars");
    const entry = repository.addEntry(workbook.id, "word", "meaning");
    repository.completePracticeSession(workbook.id, [{ entryId: entry.id, answers: [true], starred: true }], "2026-10-01");
  }, async ({ key }) => {
    assert.match(await key(ENTER, /Page 1\/1/), /#1 +│ word ★/);
    await key("/setting", /\/setting/);
    await key(ENTER, /Daily goal/);
    await key(LEFT, /Text-to-speech/);
    await key(LEFT, /Tier colors/);
    await key(DOWN, /> Tier colors/);
    await key(DOWN, /> Tier-colored selection/);
    await key(DOWN, /> Stars in the list +‹ On ›/);
    await key(" ", /> Stars in the list \* +‹ Off ›/);
    await key("\x13", /Saved\./);
    await key(ESC, /←\/→ tabs/);
    const list = await key(ESC, /Page 1\/1/);
    assert.match(list, /#1 +│ word/);
    assert.doesNotMatch(list, /★/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Tier:\s+Green ★/);
  });
});
