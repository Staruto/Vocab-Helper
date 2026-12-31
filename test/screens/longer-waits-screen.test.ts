import assert from "node:assert/strict";
import test from "node:test";
import { DOWN, ENTER, ESC, withTui } from "../support/tui.js";

test("turning off longer waits in Settings brings a word back to 15 days", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Waits");
    const entry = repository.addEntry(workbook.id, "word", "meaning");
    for (const day of ["01", "02", "03"]) repository.completePracticeSession(workbook.id, [{ entryId: entry.id, answers: [true] }], `2026-10-${day}`);
  }, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /(?:next test|due since) Nov 2\b/);
    await key(ESC, /Page 1\/1/);
    await key("/setting", /\/setting/);
    await key(ENTER, /Daily goal/);
    await key(DOWN, /> Daily goal/);
    assert.match(await key(DOWN, /> Longer waits +‹ On ›/), /Words right 3 times in a row wait 30 days, and 5 times 60 days if every type\s+of question was right\./);
    assert.match(await key(" ", /> Longer waits \* +‹ Off ›/), /Words without a star wait 15 days at most/);
    await key("\x13", /Saved\./);
    await key(ESC, /←→ tabs/);
    await key(ESC, /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /(?:next test|due since) Oct 18/);
    await key(ESC, /Page 1\/1/);
    await key("/test 1", /\/test 1/);
    await key(ENTER, /Question 1 of 1/);
    await key("word", /> word/);
    assert.match(await key(ENTER, /Correct!/), /^ +4 in a row\. If it felt easy, star it with Ctrl\+T\.\s*$/m);
  });
});
