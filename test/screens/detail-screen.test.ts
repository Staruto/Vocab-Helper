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

test("detail page keyboard flow preserves carets and drafts, owns navigation, and saves only after confirmation", { timeout: 30_000 }, async () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-detail-screen-"));
  const path = join(directory, "vocab.db");
  const repository = new VocabularyRepository(path);
  const workbook = repository.createConfiguredWorkbook({
    name: "Detail keyboard test", vocabularyKind: "non_language", vocabularyLabel: "Word", vocabularyLanguageCode: null,
    presetAttributes: [], meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }, { position: 2, label: "Other meaning", languageCode: null }],
    optionalAttributes: Array.from({ length: 3 }, (_, index) => ({ key: `note_${index}`, label: `Note ${index}`, role: "optional", languageCode: null, required: false, visible: false, displayOrder: index + 1 })),
    tagTypes: [
      { name: "Labels", visible: true, tags: [{ name: "one" }, { name: "two" }] },
      { name: "Hidden", visible: false, tags: [{ name: "secret" }] },
      { name: "Empty", visible: false, tags: [] },
    ],
  });
  const types = repository.listTagTypes(workbook.id);
  const entry = repository.addEntry(workbook.id, "猫", "primary", ["primary", "secondary"], { note_0: "long text ".repeat(25) }, [types[0].tags[0].id, types[1].tags[0].id]);
  repository.addEntry(workbook.id, "second", "next meaning");
  repository.completePracticeSession(workbook.id, [{ entryId: entry.id, answers: [false, true] }], "2026-10-30");
  const historyBefore = repository.listDailyPractice(workbook.id);
  repository.close();

  // Exercise the real app and Ink input/rendering using terminal-shaped pipe streams.
  const source = `
    process.stdin.isTTY = true;
    process.stdin.setRawMode = () => {};
    process.stdout.isTTY = true;
    process.stdout.columns = 80;
    process.stdout.rows = 24;
    process.on('message', ({width, height}) => {
      process.stdout.columns = width; process.stdout.rows = height;
      process.stdout.emit('resize');
    });
    await import(${JSON.stringify(new URL("../../src/index.tsx", import.meta.url).href)});
  `;
  const child = spawn(process.execPath, ["--import", "tsx", "--input-type=module", "-e", source], {
    env: { ...process.env, VOCAB_HELPER_DB_PATH: path, FORCE_COLOR: "3", TERM: "xterm-256color", CI: "false", NODE_NO_WARNINGS: "1" },
    stdio: ["pipe", "pipe", "pipe", "ipc"],
  });
  const { stdin, stdout, stderr: errorStream } = child;
  assert.ok(stdin && stdout && errorStream);
  let output = ""; let stderr = "";
  stdout.on("data", (chunk: Buffer) => { output += chunk.toString(); });
  errorStream.on("data", (chunk: Buffer) => { stderr += chunk.toString(); });
  function latestFrame(): string {
    const start = Math.max(output.lastIndexOf("\x1b[G"), output.lastIndexOf("\x1b[H"));
    return output.slice(start < 0 ? 0 : start + 3);
  }
  async function frame(expected: RegExp): Promise<string> {
    const deadline = Date.now() + 5_000;
    while (!expected.test(stripVTControlCharacters(output))) {
      assert.equal(child.exitCode, null, `App exited: ${stderr}`);
      if (Date.now() > deadline) assert.fail(`Missing ${expected}: ${stripVTControlCharacters(output)}\n${stderr}`);
      await delay(20);
    }
    await delay(50); // Let input subscriptions and throttled terminal rendering settle.
    return latestFrame();
  }
  const key = async (input: string, expected: RegExp): Promise<string> => {
    output = ""; stdin.write(input); return frame(expected);
  };
  const line = (rendered: string, label: string): string => {
    const found = rendered.split("\n").find((line) => stripVTControlCharacters(line).includes(`${label}:`));
    assert.ok(found, `Missing the line of ${label}`);
    return found;
  };
  const YELLOW = /38;2;229;198;95m/;
  const down = "\x1b[B"; const up = "\x1b[A";
  try {
    await frame(/> Detail keyboard test/);
    await key("\r", /Page 1\/1/);
    await key("/edit", /\/edit/);
    await key("\r", /or type its ID here/);
    await key(String(entry.id), /\/edit 1/);
    let rendered = await key("\r", /Esc\/Ctrl\+S exit/);
    assert.match(stripVTControlCharacters(rendered), /Edit - 猫 +Tests 2 · Error count \d/);
    assert.match(stripVTControlCharacters(rendered), /1 +Word: 猫 *\n +2 +Meaning: primary/);
    assert.equal((rendered.match(/\x1b\[47m/g) ?? []).length, 1); // One caret, after the word.
    rendered = await key("X", /1\* +Word: 猫X/);
    assert.match(line(rendered, "Word"), YELLOW);
    assert.match(stripVTControlCharacters(rendered), /Changes Word\./);
    rendered = await key(down, /Meaning: primary/);
    assert.doesNotMatch(line(rendered, "Meaning"), YELLOW);
    await key("\x1b[FZ", /Meaning: primaryZ/);
    await key(`${up}\x1b[F!`, /Word: 猫X!/);
    rendered = await key("\x1b", /Unsaved vocabulary changes/);
    assert.match(stripVTControlCharacters(rendered), /Changes Word, Meaning\.[\s\S]*> Save Changes \(Preserve Test Data\)/);
    await key(down, /> Save Changes \(Reset Test Data\)/);
    await key(down, /> Discard Changes/);
    await key(down, /> Continue Editing/);
    await key("\r", /Word: 猫X!/);
    await key("\x13", /Unsaved vocabulary changes/);
    await key(down, /> Save Changes \(Reset Test Data\)/);
    await key(down, /> Discard Changes/);
    rendered = await key("\r", /Ctrl\+E edit/);
    assert.match(stripVTControlCharacters(rendered), /← +猫 +second →/);
    assert.match(stripVTControlCharacters(rendered), /\nLabels +\[one\] *\n[ \n]*Meaning +primary *\nOther meaning +secondary/);
    assert.doesNotMatch(stripVTControlCharacters(rendered), /Word:|Note 1/); // Only the form lists the word again and empty fields.
    await key("\x05", /Esc\/Ctrl\+S exit/);
    await key("\x1b", /Ctrl\+E edit/); // An unchanged exit skips confirmation.
    await key("\x1b[C", /← 猫 +second +→/);
    await key("\x1b[D", /← +猫 +second →/);
    await key("\x1b", /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key("\r", /Ctrl\+E edit/);
    await key("\x05", /Esc\/Ctrl\+S exit/);
    await key("!", /Word:\s+猫!/);
    await key("\x1b[6~", /Enter choose tags/); // Page Down, to the last lines.
    rendered = await key(up, /Hidden: secret/);
    output = ""; child.send({ width: 34, height: 12 });
    rendered = await frame(/Hidden:/);
    assert.ok(stripVTControlCharacters(rendered).split("\n").length <= 13);
    await key("\r", /Select tags/);
    await key(" ", /\[ \] secret/);
    await key("\x1b", /Hidden: secret/); // Cancelling the picker keeps the line.
    await key("\r", /Select tags/);
    await key(" ", /\[ \] secret/);
    await key("\x13", /Unsaved vocabulary changes/); // Pending picker selection participates in exit.
    rendered = await key("\x1b", /\* +Hidden: *\n/);
    assert.match(line(rendered, "Hidden"), YELLOW);
    await key(down, /Empty:/);
    await key("\r", /No tags configured/);
    await key("\r", /Empty:/);
    await key("\x13", /Unsaved vocabulary changes/);
    await key("\r", /↑↓ scroll/); // Details scroll in a short terminal, so enlarge it to read every field.
    output = ""; child.send({ width: 34, height: 60 });
    rendered = await frame(/Review +Yellow/);
    assert.match(stripVTControlCharacters(rendered).replace(/\s+/g, " "), /Review Yellow · (?:next test|due since) Nov 6.* · last tested Oct 30/);
    assert.doesNotMatch(stripVTControlCharacters(output), /Hidden:/);
    await key("\x05", /Esc\/Ctrl\+S exit/);
    await key("?", /Word: 猫!\?/);
    await key("\x13", /Unsaved vocabulary changes/);
    await key(down, /> Save Changes \(Reset Test Data\)/);
    rendered = await key("\r", /Ctrl\+R first · Esc back/); // The reset word is new, so it can be marked to learn first.
    assert.match(stripVTControlCharacters(rendered).replace(/\s+/g, " "), /Review New · not tested yet/);
    // Creation uses the same editor and does not insert on blank exit or discard.
    await key("\x1b", /Page 1\/1/);
    output = ""; child.send({ width: 80, height: 40 });
    await frame(/Page 1\/1/);
    await key("/add", /\/add/);
    rendered = await key("\r", /New Vocabulary/);
    assert.match(stripVTControlCharacters(rendered), /1 +Word: *\n[\s\S]*Empty:/);
    await key("\x1b", /Page 1\/1/);
    await key("/add", /\/add/);
    await key("\r", /New Vocabulary/);
    await key("discarded", /Word: discarded/);
    rendered = await key("\x13", /Unsaved vocabulary changes/);
    assert.doesNotMatch(stripVTControlCharacters(rendered), /Test Data/);
    assert.equal((stripVTControlCharacters(rendered).match(/Changes/g) ?? []).length, 2);
    await key(down, /> Discard Changes/);
    await key("\r", /Page 1\/1/);
    await key("/add", /\/add/);
    await key("\r", /New Vocabulary/);
    await key("created", /Word: created/);
    stdin.write("\x1b[C"); await delay(70); // Entry navigation stays disabled without repainting.
    await key("\x13", /Unsaved vocabulary changes/);
    rendered = await key("\r", /Ctrl\+E edit/);
    assert.match(stripVTControlCharacters(rendered), /← second +created +→/);
    await key("\x05", /Esc\/Ctrl\+S exit/);
    await key("\r", /Edit - created/); // Enter goes to the next empty field.
    await key("new meaning", /Meaning: new meaning/);
    await key("\r", /Esc\/Ctrl\+S exit/);
    await key("alternate", /Other meaning: alternate/);
    await key(`${up}\x1b[F!`, /Meaning: new meaning!/);
    for (let index = 0; index < 5; index++) await key(down, /Esc\/Ctrl\+S exit/);
    await key("\r", /Select tags/);
    await key(" ", /one/);
    await key("\x13", /Unsaved vocabulary changes/);
    await key(down, /> Save Changes \(Reset Test Data\)/);
    await key(down, /> Discard Changes/);
    await key(down, /> Continue Editing/);
    await key("\r", /Labels: one/);
    await key("\x13", /Unsaved vocabulary changes/);
    rendered = await key("\r", /Ctrl\+E edit/);
    assert.match(stripVTControlCharacters(rendered), /← second +created +→/);
    assert.match(stripVTControlCharacters(rendered), /Other meaning +alternate/);
    await key("\x05", /Esc\/Ctrl\+S exit/);
    await key("!", /Word: created!/);
    rendered = await key("\x13", /Unsaved vocabulary changes/);
    assert.match(stripVTControlCharacters(rendered), /Save Changes \(Preserve Test Data\)/);
    await key("\r", /Ctrl\+E edit/); // The created entry is updated rather than inserted again.
    await key("\x1b[D", /← 猫!\? +second +created! →/);
    await key("\x1b[C", /← second +created! +→/);
    await key("\x1b", /Page 1\/1/);
    assert.equal(stderr, "");
    const verify = new VocabularyRepository(path);
    try {
      const saved = verify.getEntry(entry.id)!;
      assert.equal(saved.vocabulary, "猫!?");
      assert.deepEqual(saved.meanings, ["primary", "secondary"]);
      assert.deepEqual(saved.tags.map((tag) => tag.id), [types[0].tags[0].id]);
      assert.equal(saved.testCount, 0);
      assert.equal(saved.tier, "gray");
      assert.equal(verify.listEntries(workbook.id)[1].vocabulary, "second");
      assert.deepEqual(verify.listDailyPractice(workbook.id), historyBefore);
      assert.equal(verify.listEntries(workbook.id).length, 3);
      const created = verify.listEntries(workbook.id).find((item) => item.vocabulary === "created!")!;
      assert.deepEqual(created.meanings, ["new meaning!", "alternate"]);
      assert.deepEqual(created.tags.map((tag) => tag.id), [types[0].tags[0].id]);
    } finally { verify.close(); }
  } finally {
    if (child.exitCode === null && child.signalCode === null) {
      const closed = once(child, "close");
      child.kill(); await closed;
    }
    unlinkSync(path); rmdirSync(directory);
  }
});
