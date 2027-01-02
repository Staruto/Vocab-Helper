import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { mkdtempSync, rmdirSync, unlinkSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { stripVTControlCharacters } from "node:util";
import { VocabularyRepository } from "../../src/data/db.js";
import { ENTER, ESC, UP, withTui } from "../support/tui.js";

test("row selection opens details and restores the search, the command draft, and the selected word", { timeout: 30_000 }, async () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-selection-screen-"));
  const path = join(directory, "vocab.db");
  const repository = new VocabularyRepository(path);
  const workbook = repository.createConfiguredWorkbook({
    name: "Selection keyboard test", vocabularyKind: "non_language", vocabularyLabel: "Word", vocabularyLanguageCode: null,
    presetAttributes: [], meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }], optionalAttributes: [],
    tagTypes: [{ name: "Labels", visible: true, tags: [{ name: "noun" }] }],
  });
  const tagId = repository.listTagTypes(workbook.id)[0].tags[0].id;
  for (let index = 1; index <= 25; index++) repository.addEntry(workbook.id, `match${index}`, `meaning${index}`, undefined, undefined, [tagId]);
  repository.addEntry(workbook.id, "unrelated", "other meaning");
  repository.setTierColorsEnabled(true);
  repository.close();
  const source = `
    process.stdin.isTTY = true;
    process.stdin.setRawMode = () => {};
    process.stdout.isTTY = true;
    process.stdout.columns = 120;
    process.stdout.rows = 50;
    await import(${JSON.stringify(new URL("../../src/index.tsx", import.meta.url).href)});
  `;
  const child = spawn(process.execPath, ["--import", "tsx", "--input-type=module", "-e", source], {
    env: { ...process.env, VOCAB_HELPER_DB_PATH: path, FORCE_COLOR: "3", TERM: "xterm-256color", CI: "false", NODE_NO_WARNINGS: "1" },
    stdio: ["pipe", "pipe", "pipe"],
  });
  let output = ""; let stderr = "";
  child.stdout.on("data", (chunk: Buffer) => { output += chunk.toString(); });
  child.stderr.on("data", (chunk: Buffer) => { stderr += chunk.toString(); });
  async function frame(expected: RegExp): Promise<string> {
    const deadline = Date.now() + 5_000;
    while (!expected.test(stripVTControlCharacters(output))) {
      assert.equal(child.exitCode, null, `App exited: ${stderr}`);
      if (Date.now() > deadline) assert.fail(`Missing ${expected}: ${stripVTControlCharacters(output)}\n${stderr}`);
      await delay(20);
    }
    await delay(80);
    const start = Math.max(output.lastIndexOf("\x1b[G"), output.lastIndexOf("\x1b[H"));
    return output.slice(start < 0 ? 0 : start + 3);
  }
  async function key(input: string, expected = /Page \d\/\d/): Promise<string> {
    output = ""; child.stdin.write(input); return frame(expected);
  }
  async function command(raw: string, expected: RegExp): Promise<string> {
    await key(raw); return key("\r", expected);
  }
  function assertSelection(rendered: string, id: number | null): void {
    const rows = rendered.split("\n").filter((line) => /^│ #\d+ /.test(stripVTControlCharacters(line)));
    const selected = rows.filter((line) => line.startsWith("\x1b[48;2;42;36;64m"));
    assert.equal(selected.length, id === null ? 0 : 1, `Unexpected selection: ${stripVTControlCharacters(rendered)}`);
    if (id === null) return;
    assert.match(stripVTControlCharacters(selected[0]), new RegExp(`^│ #${id} +│ match${id}\\s`));
    assert.match(stripVTControlCharacters(selected[0]), / noun +│.*│$/);
    assert.doesNotMatch(selected[0], /38;2;(138;138;138|90;90;90)m/); // Lighter shades on the violet background.
    const unselected = rows.find((line) => line !== selected[0]);
    assert.ok(unselected);
    assert.match(unselected, /38;2;119;119;119m/);
    assert.match(unselected, /38;2;138;138;138m/);
  }
  const up = "\x1b[A"; const down = "\x1b[B"; const left = "\x1b[D"; const right = "\x1b[C";
  try {
    await frame(/> Selection keyboard test/);
    assertSelection(await key("\r"), null);
    await key(up, /Esc leave search/);
    let rendered = await key("mat", /25 of 26 match “mat”/); // Results follow the typing.
    assertSelection(rendered, null);
    assert.match(rendered, /48;2;180;160;255m/); // Matching letters are highlighted.
    await key("chh", /0 of 26 match “matchh”/);
    assert.match(stripVTControlCharacters(await key("h", /matchhh/)), /No word matches “matchhh”\./);
    await key("\x7f"); await key("\x7f", /25 of 26 match “match”/);
    await key(left); // A nonempty input owns caret movement, rather than paging.
    await key(right);
    await key(down, /Esc clear search/);
    await key("draft", /> draft/);
    await key(up, /Enter first result/);
    assertSelection(await key("\r", /Enter details/), 1); // Enter goes to the first result.
    assertSelection(await key(down), 2);
    await key(up);
    for (let index = 0; index < 20; index++) await key(down);
    rendered = await key(up, /Enter details/);
    assertSelection(rendered, 20);
    assert.match(stripVTControlCharacters(rendered), /⌕ match /);
    assert.match(stripVTControlCharacters(rendered), /> draft/);
    child.stdin.write("ignored"); await delay(80); // Row focus must not edit either draft.
    rendered = await key(right, /Page 2\/2/);
    assertSelection(rendered, 25);
    assert.doesNotMatch(stripVTControlCharacters(rendered), /unrelated/);
    assertSelection(await key(up), 24);
    rendered = await key("\r", /Ctrl\+E edit/);
    assert.match(stripVTControlCharacters(rendered), /← match23 +match24 +match25 →/);
    await key(right, /← match24 +match25 +unrelated →/);
    await key("\x05", /Esc\/Ctrl\+S exit/);
    await key("\x1b", /Ctrl\+E edit/);
    rendered = await key("\x1b", /Page 2\/2/);
    assertSelection(rendered, 24); // Detail navigation preserves the original list selection.
    assert.match(stripVTControlCharacters(rendered), /25 of 26 match “match”/);
    assert.match(stripVTControlCharacters(rendered), /⌕ match /);
    assert.match(stripVTControlCharacters(rendered), /> draft/);
    assert.doesNotMatch(stripVTControlCharacters(rendered), /ignored|unrelated/);
    assertSelection(await key(down), 25);
    rendered = await key(down);
    assertSelection(rendered, null);
    const searchLine = rendered.split("\n").find((line) => stripVTControlCharacters(line).includes("⌕"))!;
    assert.match(searchLine, /\x1b\[47m/);
    await key(down);
    rendered = await key("!");
    assert.match(stripVTControlCharacters(rendered), /> draft!/);
    for (let index = 0; index < 6; index++) await key("\x7f");
    await command("/view 1", /Ctrl\+E edit/);
    rendered = await key("\x1b", /Page 2\/2/);
    assertSelection(rendered, null);
    assert.match(stripVTControlCharacters(rendered), /⌕ match /);
    await command("/edit 1", /Esc\/Ctrl\+S exit/);
    await key("\x1b", /Ctrl\+E edit/);
    await key("\x1b", /Page 2\/2/);
    await key("/li");
    await key("\t", /\/list /);
    await key("add asc");
    await key("\r", /List order saved/);
    await key(up);
    assertSelection(await key(up), 20);
    for (let index = 0; index < 19; index++) rendered = await key(up);
    assertSelection(rendered, 1);
    await key("\x1b", /26 words · oldest first/); // Clear search, then leave and reopen to verify a fresh command focus.
    await key("\x1b", /> Selection keyboard test/);
    assertSelection(await key("\r"), null);
  } finally {
    if (child.exitCode === null && child.signalCode === null) {
      const closed = once(child, "close"); child.kill(); await closed;
    }
    unlinkSync(path); rmdirSync(directory);
  }
});

test("Del deletes the selected word after a confirmation, and Backspace does not", { timeout: 30_000 }, async () => {
  const DEL = "\x1b[3~";
  await withTui(30, (repository) => {
    const workbook = repository.createWorkbook("Delete key");
    for (const word of ["alpha", "beta"]) repository.addEntry(workbook.id, word, "meaning");
  }, async ({ key, pieces }) => {
    await key(ENTER, /2 words · oldest first/);
    await key("/view", /> \/view/);
    await pieces(["\x1b[D", DEL], /> \/vie /); // Del edits the text while a command is typed.
    await key(ESC, /↑ search box/);
    await key(UP, /Esc leave search/);
    await key(UP, /Enter details · Ctrl\+R learn first · Del delete · \/ commands/);
    await pieces(["\x7f", UP], /Enter details/); // Up still moves to alpha, so Backspace asked nothing.
    assert.match(await key(DEL, /Delete #1 alpha and its test history\?/), /Y delete · Esc keep/);
    assert.match(await key(ESC, /Enter details/), /│ alpha/);
    await key(DEL, /Delete #1 alpha/);
    assert.doesNotMatch(await key("y", /alpha deleted\./), /│ alpha/);
    await key(DEL, /Delete #2 beta/); // The next word is selected.
    assert.doesNotMatch(await key("y", /beta deleted\./), /│ beta|Del delete/);
    await pieces([DEL, ESC], /↑ search box/); // Nothing is left to delete, and the search box has the focus.
  });
});

test("/edit, /view, and /delete act on the selected word, or ask for one", { timeout: 30_000 }, async () => {
  await withTui(30, (repository) => {
    const workbook = repository.createWorkbook("Commands");
    for (const word of ["alpha", "beta", "gamma"]) repository.addEntry(workbook.id, word, "meaning");
  }, async ({ key }) => {
    await key(ENTER, /3 words · oldest first/);
    await key("/edit", /> \/edit/);
    assert.match(await key(ENTER, /Choose a word in the list first, or type its ID here\./), /> \/edit /);
    assert.doesNotMatch(await key("9", /> \/edit 9/), /Choose a word/); // The next key clears a message.
    await key(ENTER, /Entry #9 was not found\./);
    await key(ESC, /↑ search box/);
    assert.match(await key(UP, /Esc leave search/), /⌕ Search words/); // The caret covers the first letter and moves nothing.
    await key(ESC, /↑ search box/); // Esc in an empty search box stays in the workbook.
    await key(UP, /Esc leave search/);
    await key(UP, /Enter details/);
    await key(UP, /Enter details/);
    await key("/view", /> \/view/);
    await key(ENTER, /← alpha +beta +gamma →/);
    await key(ESC, /Enter details/);
    await key("/edit", /> \/edit/);
    await key(ENTER, /Edit - beta/);
    await key(ESC, /Ctrl\+E edit/);
    await key(ESC, /Enter details/);
    await key("/delete", /> \/delete/);
    assert.match(await key(ENTER, /Delete #2 beta and its test history\?/), /Y delete · Esc keep/);
    const kept = await key(ESC, /Enter details/);
    assert.match(kept, /│ beta/);
    assert.doesNotMatch(kept, /Delete #2/);
    await key("/delete", /> \/delete/);
    await key(ENTER, /Y delete/);
    assert.doesNotMatch(await key("y", /beta deleted\./), /│ beta/);
    await key("/view", /> \/view/);
    await key(ENTER, /← alpha +gamma +→/); // The word after the deleted one is selected.
  });
});
