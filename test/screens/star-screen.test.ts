import assert from "node:assert/strict";
import test from "node:test";
import { DOWN, ENTER, ESC, leaveTest, LEFT, RIGHT, withTui } from "../support/tui.js";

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
    assert.match(await key(ENTER, /Review +Green · /), /Ctrl\+T star/);
    const starred = await key(CTRL_T, /Review +Green ★ · /);
    assert.match(starred, /(?:next test|due since) Nov 30/);
    assert.match(starred, /Starred\. Next test: 2026-11-30\. A mistake removes the star\./);
    assert.match(starred, /Ctrl\+T unstar/);
    assert.doesNotMatch(await key(RIGHT, /Review +New · not tested yet/), /Ctrl\+T/);
    assert.match(await key(CTRL_T, /Only tested words with no errors/), /Review +New · not tested yet/);
    assert.match(await key(ESC, /Page 1\/1/), /#1 +│ green-word ★/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Review +Green ★ · /);
    assert.match(await key(CTRL_T, /Star removed\./), /Green · (?:next test|due since) Oct 16/);
  });
});

test("Ctrl+T stars a word during practice, and only a finished session saves it", { timeout: 30_000 }, async () => {
  await withTui(14, (repository) => {
    repository.addEntry(repository.createWorkbook("Stars").id, "word", "meaning");
  }, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    const answerAndStar = async () => {
      await key("/test 1", /\/test 1/);
      await key(ENTER, /Question 1 of 1/);
      await key("word", /> word/);
      assert.match(await key(ENTER, /Correct!/), /Ctrl\+T star · Ctrl\+R soon · Tab view details/);
      assert.match(await key(CTRL_T, /★ Starred\. Next test in 60 days/), /Correct![\s\S]*Ctrl\+T unstar/);
    };
    await answerAndStar();
    assert.doesNotMatch(await leaveTest(key), /★/);
    await answerAndStar();
    assert.match(await key("\t", /Enter continue · Esc back/), /★ Starred\./);
    assert.doesNotMatch(await key(CTRL_T, /Ctrl\+T star/), /★/);
    assert.match(await key(ESC, /Tab view details/), /Correct!/);
    await key(CTRL_T, /★ Starred\./);
    await key(ENTER, /1 of 1 right the first time/);
    assert.match(await key(ESC, /Page 1\/1/), /#1 +│ word ★/);
  });
});

test("practice and entry details suggest a star after 3 and 5 correct sessions in a row", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Stars");
    const entry = repository.addEntry(workbook.id, "word", "meaning");
    for (const day of ["01", "02"]) repository.completePracticeSession(workbook.id, [{ entryId: entry.id, answers: [true] }], `2026-10-${day}`);
  }, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    const practice = async (answer: string, expected: RegExp) => {
      await key("/test 1", /\/test 1/);
      await key(ENTER, /Question 1 of 1/);
      await key(answer, new RegExp(`> ${answer}`));
      return key(ENTER, expected);
    };
    const finish = async () => { await key(ENTER, /1 of 1 right the first time/); await key(ESC, /Page 1\/1/); };
    await practice("word", /Correct![\s\S]* 3 in a row\. Next test in 30 days\. If it felt easy, star it for 60\./);
    await key("\t", /Green · 3 right in a row, consider a star ·/);
    await finish();
    await practice("word", /Correct![\s\S]* 4 in a row\./);
    await finish();
    assert.match(await practice("word", /Correct![\s\S]* 5 in a row\. You know this word well\. Next test in 60 days\./), /Ctrl\+T star/);
    assert.doesNotMatch(await key(CTRL_T, /★ Starred\./), /in a row/);
    await key(CTRL_T, / 5 in a row\./);
    await finish();
    await key("/view 1", /\/view 1/);
    await key(ENTER, /5 right in a row, you\s+know this well ·/);
    await key(CTRL_T, /5 right in a row ·/);
    await key(ESC, /Page 1\/1/);
    assert.doesNotMatch(await practice("wrong", /Incorrect!/), /in a row/);
    assert.doesNotMatch(await key(ENTER, /Enter continue/), /in a row|Ctrl\+T/);
    assert.doesNotMatch(await key("\t", /Review +Green/), /in a row/);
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
    await key(ESC, /←→ tabs/);
    const list = await key(ESC, /Page 1\/1/);
    assert.match(list, /#1 +│ word/);
    assert.doesNotMatch(list, /★/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Review +Green ★ · /);
  });
});
