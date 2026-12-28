import assert from "node:assert/strict";
import test from "node:test";
import { ENTER, ESC, RIGHT, withTui } from "../support/tui.js";

test("M moves a green entry to the blue tier and back, and explains why others cannot join", { timeout: 30_000 }, async () => {
  await withTui(40, (repository) => {
    const workbook = repository.createWorkbook("Blue tier");
    const green = repository.addEntry(workbook.id, "green-word", "meaning");
    repository.addEntry(workbook.id, "gray-word", "meaning");
    repository.completePracticeSession(workbook.id, [{ entryId: green.id, answers: [true] }], "2026-10-01");
  }, async ({ key }) => {
    await key(ENTER, /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    assert.match(await key(ENTER, /Tier:\s+Green/), /M blue tier/);
    const blue = await key("m", /Tier:\s+Blue/);
    assert.match(blue, /Next deadline:\s+2026-11-30/);
    assert.match(blue, /Moved to the blue tier\. Next test: 2026-11-30\./);
    assert.match(blue, /M green tier/);
    const gray = await key(RIGHT, /Tier:\s+Gray/);
    assert.doesNotMatch(gray, /M (blue|green) tier/);
    assert.match(await key("m", /Only tested words with no errors/), /Tier:\s+Gray/);
    await key(ESC, /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key(ENTER, /Tier:\s+Blue/);
    assert.match(await key("m", /Tier:\s+Green/), /Next deadline:\s+2026-10-16/);
  });
});
