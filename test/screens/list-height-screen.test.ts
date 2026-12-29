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

test("workbook page fits short terminals, shows full help, and Esc closes the palette first", { timeout: 30_000 }, async () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-height-screen-"));
  const path = join(directory, "vocab.db");
  const repository = new VocabularyRepository(path);
  const workbook = repository.createConfiguredWorkbook({
    name: "Height test", vocabularyKind: "non_language", vocabularyLabel: "Word", vocabularyLanguageCode: null,
    presetAttributes: [], meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }], optionalAttributes: [], tagTypes: [],
  });
  for (let index = 1; index <= 25; index++) repository.addEntry(workbook.id, `word${index}`, `meaning${index}`);
  repository.close();
  const source = `
    process.stdin.isTTY = true;
    process.stdin.setRawMode = () => {};
    process.stdout.isTTY = true;
    process.stdout.columns = 80;
    process.stdout.rows = 24;
    process.on("message", (rows) => { process.stdout.rows = rows; process.stdout.emit("resize"); });
    await import(${JSON.stringify(new URL("../../src/index.tsx", import.meta.url).href)});
  `;
  const child = spawn(process.execPath, ["--import", "tsx", "--input-type=module", "-e", source], {
    env: { ...process.env, VOCAB_HELPER_DB_PATH: path, FORCE_COLOR: "3", TERM: "xterm-256color", CI: "false", NODE_NO_WARNINGS: "1" },
    stdio: ["pipe", "pipe", "pipe", "ipc"],
  });
  let output = ""; let stderr = "";
  child.stdout!.on("data", (chunk: Buffer) => { output += chunk.toString(); });
  child.stderr!.on("data", (chunk: Buffer) => { stderr += chunk.toString(); });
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
    output = ""; child.stdin!.write(input); return frame(expected);
  }
  function assertFits(rendered: string, rows: number): string {
    const text = stripVTControlCharacters(rendered).replace(/\n$/, "");
    assert.ok(text.split("\n").length < rows, `Expected fewer than ${rows} rows:\n${text}`);
    assert.doesNotMatch(output, /\x1b\[2J/, "The whole terminal was repainted");
    return text;
  }
  try {
    await frame(/Selected: Height test/);
    let text = assertFits(await key("\r"), 24);
    assert.match(text, /^ {34}Height test +Today 0 words\n[^]*25 words · oldest first · ← Page 1\/3 →$/m);
    assert.match(text, /│ ID +│ Word /);
    assert.match(text, /#1 +│ word1 /);
    assert.match(text, /Page 1\/3/);
    assert.match(text, /Esc menu/);
    assert.equal(text.match(/Esc/g)?.length, 1);

    await key("\x1b[A");
    let rendered = "";
    for (let index = 0; index < 10; index++) rendered = await key("\x1b[A");
    text = assertFits(rendered, 24);
    const selected = rendered.split("\n").filter((line) => /\x1b\[7m/.test(line) && /#\d+ /.test(line));
    assert.equal(selected.length, 1);
    assert.match(stripVTControlCharacters(selected[0]), /#1 +│ word1 /);

    for (let index = 0; index < 11; index++) await key("\x1b[B");
    text = assertFits(await key("/del", /Delete the selected word/), 24);
    assert.match(text, /↑↓ choose · Enter run · Esc clear/);
    text = assertFits(await key("\x1b"), 24);
    assert.match(text, /^ {34}Height test +Today 0 words\n[^]*25 words · oldest first · ← Page 1\/3 →$/m);
    assert.doesNotMatch(text, /\/del/);

    text = assertFits(await key("/delete 13", /> \/delete 13/), 24);
    assert.match(text, /Enter run · Esc clear/);
    assert.doesNotMatch(text, /Esc menu/);
    text = assertFits(await key("\x1b"), 24);
    assert.match(text, /^ {34}Height test +Today 0 words\n[^]*25 words · oldest first · ← Page 1\/3 →$/m);
    assert.match(text, /Esc menu/);
    assert.doesNotMatch(text, /\/delete/);

    assertFits(await key("/zzz", /No matching commands/), 24);
    await key("\x1b");

    await key("\x1b[A"); await key("\x1b[A"); // Select the last row, then start a command from it.
    rendered = await key("/", /\/list/);
    text = assertFits(rendered, 24);
    assert.match(text, /^> \/ *$/m);
    const held = rendered.split("\n").filter((line) => /\x1b\[7m/.test(line) && /#\d+ /.test(stripVTControlCharacters(line)));
    assert.equal(held.length, 1); // The word stays selected, and in view, while a command is typed.
    assert.match(stripVTControlCharacters(held[0]), /#10 +│ word10 /);
    assert.match(stripVTControlCharacters(await key("del", /Delete the selected word/)), /^> \/del *$/m);
    await key("\x1b");
    await key("\x1b[B"); await key("\x1b[B"); // Clearing the command went back to the word.
    await key("draft", /> draft/);
    await key("\x1b[A"); await key("\x1b[A");
    text = assertFits(await key("/del", /Delete the selected word/), 24); // One chunk replaces the old draft.
    assert.match(text, /^> \/del *$/m);
    await key("\x1b");

    assertFits(await key("/list", /Order and refresh/), 24);
    assertFits(await key("\r", /Select a list order/), 24);
    await key("\x1b", /Enter details/);

    await key("/help", /Show command help/);
    text = assertFits(await key("\r", /Help - Height test/), 24);
    for (const name of ["list", "search", "add", "import", "edit", "delete", "menu", "help", "setting", "tag", "view", "profile", "test", "exit"]) {
      assert.match(text, new RegExp(`/${name} `));
    }
    assert.match(text, /Esc clears a command or search/);
    await key("\x1b", /Page 1\/3/);

    await key("\x1b[C", /Page 2\/3/); // Selects word20, which must stay on the visible page after resizing.
    output = ""; child.send(50);
    text = stripVTControlCharacters(await frame(/Page 1\/2/));
    assert.match(text, /#20 +│ word20 /);
    output = ""; child.send(16);
    text = stripVTControlCharacters(await frame(/Page 7\/9/));
    assert.match(text, /#20 +│ word20 /);
    text = assertFits(await key("/", /\/list/), 16);
    await key("\x1b");
    await key("/help", /Show command help/);
    text = assertFits(await key("\r", /↑↓ scroll/), 16);
    assert.doesNotMatch(text, /\/exit/);
    for (let index = 0; index < 8; index++) rendered = await key("\x1b[B", /Esc close/); // 20 help lines in 12 rows.
    assert.match(assertFits(rendered, 16), /Esc clears a command or search/);
    await key("\x1b", /Page 7\/9/);
    await key("\x1b", /Create new workbook/); // The short menu omits its selection summary.
  } finally {
    if (child.exitCode === null && child.signalCode === null) {
      const closed = once(child, "close"); child.kill(); await closed;
    }
    unlinkSync(path); rmdirSync(directory);
  }
});
