import assert from "node:assert/strict";
import { join } from "node:path";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { DOWN, ENTER, ESC, UP, withTui } from "../support/tui.js";

const CTRL_C = "\x03";

function seed(repository: VocabularyRepository): void {
  const workbook = repository.createWorkbook("Exit");
  for (const number of [1, 2, 3]) repository.addEntry(workbook.id, `word${number}`, `meaning${number}`);
}

const askedWord = (page: string): string => page.match(/meaning\d/)![0].replace("meaning", "word");

test("an unfinished test asks before it is left, and otherwise goes on where it was", { timeout: 30_000 }, () => withTui(24, seed, async ({ key, pieces, directory }) => {
  await key(ENTER, /Page 1\//);
  await key("/test 3", /\/test 3/);
  const word = askedWord(await key(ENTER, /Question 1 of 3[^]*Esc leave/));
  await key("wor", /> wor /);
  let page = await key(ESC, /Leave this test\?/);
  assert.match(page, /No answers yet, so nothing is lost\.[^]*> Continue the test\s+Leave now[^]*↑↓ choose · Enter confirm · Esc continue the test/);
  await key(ESC, /Question 1 of 3[^]*> wor /);
  await key(ESC, /Leave this test\?/);
  await pieces(["x", ENTER], /Question 1 of 3[^]*> wor /); // Letters do nothing there, and Enter goes on.
  await key(word.slice(3), new RegExp(`> ${word}`));
  await key(ENTER, /Correct!/);

  page = await key(ESC, /Your answers for 1 word won't be saved\./);
  await key(UP, /> Leave without saving/); // The choices go around.
  await key(DOWN, /> Continue the test/);
  await key(ENTER, /Correct!/);
  await key("\t", /Enter continue · Esc back/);
  assert.match(await key(CTRL_C, /Quit the app\?/), /Your answers for 1 word won't be saved\.[^]*> Continue the test\s+Quit without saving/);
  await key(ESC, /Enter continue · Esc back/);
  await key(ESC, /Correct!/); // Leaves only the details.

  await key(ESC, /Leave this test\?/);
  await key(DOWN, /> Leave without saving/);
  await key(ENTER, /Page 1\//);
  const repository = new VocabularyRepository(join(directory, "vocab.db"));
  try { assert.deepEqual(repository.listEntries(1).map(({ testCount }) => testCount), [0, 0, 0]); } finally { repository.close(); }
}));

for (const [name, keys] of [["Ctrl+C twice quits", [CTRL_C]], ["the choice to quit quits", [DOWN, ENTER]]] as const) {
  test(`in a test, ${name}`, { timeout: 30_000 }, () => withTui(24, seed, async ({ key, pieces }) => {
    await key(ENTER, /Page 1\//);
    await key("/test 1", /\/test 1/);
    await key(ENTER, /Question 1 of 1/);
    await key(CTRL_C, /Quit the app\?[^]*Quit now/);
    await assert.rejects(pieces([...keys], /The app goes on/), { message: /^App exited/, actual: 0 }); // The exit code.
  }, 80, "process.channel.unref();")); // Otherwise the connection to this test keeps the process alive.
}

test("results that could not be saved are not lost by accident", { timeout: 30_000 }, () => withTui(24, seed, async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/test 1", /\/test 1/);
  const word = askedWord(await key(ENTER, /Question 1 of 1/));
  await key(word, new RegExp(`> ${word}`));
  await key(ENTER, /Correct!/);
  await key(ENTER, /The disk is full[^]*Enter retry saving · Esc discard results/);
  await key(ESC, /Your answers for 1 word won't be saved\./);
  await key(ESC, /Enter retry saving/);
  await key(ENTER, /1 of 1 right the first time/);
}, 80, `
  const { VocabularyRepository } = await import(${JSON.stringify(new URL("../../src/data/db.ts", import.meta.url).href)});
  const save = VocabularyRepository.prototype.completePracticeSession;
  VocabularyRepository.prototype.completePracticeSession = () => {
    VocabularyRepository.prototype.completePracticeSession = save;
    throw new Error("The disk is full.");
  };
`));
