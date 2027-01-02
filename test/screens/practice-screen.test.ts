import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { stripVTControlCharacters } from "node:util";
import { VocabularyRepository } from "../../src/data/db.js";
import { defaultTtsConfigDirectory, DEFAULT_VOICEVOX_ENDPOINT, TtsEngineConfigStore } from "../../src/tts/tts-engine-config.js";
import { presetAttributes } from "../support/questions.js";
import { DOWN, ENTER, ESC, leaveTest, UP, withTui } from "../support/tui.js";

test("vocabulary and practice details report a saved VOICEVOX voice reset and support normal navigation", { timeout: 30_000 }, async () => {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-practice-screen-"));
  const path = join(directory, "vocab.db");
  const repository = new VocabularyRepository(path);
  const workbook = repository.createWorkbook("Practice keyboard test", "Vocabulary", "JP");
  const entry = repository.addEntry(workbook.id, "word", "definition");
  repository.updateWorkbookSettingsSections(workbook.id, { tts: { enabled: true, providerId: "voicevox-ja" } });
  repository.close();
  const env = { ...process.env, LOCALAPPDATA: directory, XDG_CONFIG_HOME: directory, XDG_CACHE_HOME: directory, HOME: directory,
    VOCAB_HELPER_DB_PATH: path, VOCAB_HELPER_VOICEVOX_SPEAKER: "3", FORCE_COLOR: "3", TERM: "xterm-256color", CI: "false", NODE_NO_WARNINGS: "1" };
  const store = new TtsEngineConfigStore(defaultTtsConfigDirectory("win32", env, directory));
  await store.save("voicevox", { voice: { endpoint: DEFAULT_VOICEVOX_ENDPOINT, styleId: 0, character: "Character", style: "Style" } });
  const source = `
    process.stdin.isTTY = true;
    process.stdin.setRawMode = () => {};
    process.stdout.isTTY = true;
    process.stdout.columns = 80;
    process.stdout.rows = 24;
    Object.defineProperty(process, "platform", { value: "win32" });
    const { WindowsWavAudioPlayer } = await import(${JSON.stringify(new URL("../../src/tts/audio-player.ts", import.meta.url).href)});
    const { WindowsJapaneseTtsProvider } = await import(${JSON.stringify(new URL("../../src/tts/providers/windows-japanese-tts.ts", import.meta.url).href)});
    WindowsWavAudioPlayer.prototype.play = async () => console.log("Played style 0");
    WindowsJapaneseTtsProvider.prototype.check = async () => {};
    const fetchOriginal = globalThis.fetch;
    globalThis.fetch = async (url, init) => {
      if (new URL(url).protocol === "data:") return fetchOriginal(url, init);
      if (url.endsWith("/version")) return Response.json("0.24.0");
      if (url.endsWith("/speakers")) return Response.json([{ name: "Character", styles: [{ name: "Style", id: 0 }] }]);
      if (!url.endsWith("speaker=0")) throw new Error("Wrong playback speaker");
      const wav = Buffer.from("524946462600000057415645666d74201000000001000100c05d000080bb00000200100064617461020000000000", "hex");
      return url.includes("/audio_query?") ? Response.json({}) : new Response(wav);
    };
    await import(${JSON.stringify(new URL("../../src/index.tsx", import.meta.url).href)});
  `;
  const child = spawn(process.execPath, ["--import", "tsx", "--input-type=module", "-e", source], {
    env,
    stdio: ["pipe", "pipe", "pipe"],
  });
  let output = ""; let stderr = "";
  child.stdout.on("data", (chunk: Buffer) => { output += chunk.toString(); });
  child.stderr.on("data", (chunk: Buffer) => { stderr += chunk.toString(); });
  async function frame(expected: RegExp): Promise<void> {
    const deadline = Date.now() + 5_000;
    while (!expected.test(stripVTControlCharacters(output))) {
      assert.equal(child.exitCode, null, `App exited: ${stderr}`);
      if (Date.now() > deadline) assert.fail(`Missing ${expected}: ${stripVTControlCharacters(output)}\n${stderr}`);
      await delay(20);
    }
    await delay(50);
  }
  async function key(input: string, expected: RegExp): Promise<void> {
    output = "";
    child.stdin.write(input);
    await frame(expected);
  }
  try {
    await frame(/> Practice keyboard test/);
    await key("\r", /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key("\r", /P vocabulary/);
    await key("p", /Played style 0/);
    await key("\x1b", /Page 1\/1/);
    await key("/setting", /\/setting/);
    await key("\r", /General +Attributes/);
    for (const section of [/Fields that every word/, /Organize tags/, /Default import file/, /Meaning questions/, /Tier colors/, /Text-to-speech/]) {
      await key("\x1b[C", section);
    }
    await key("\x1b[B", /> Text-to-speech/);
    await key("\x1b[B", /> Engine +‹ VOICEVOX ›/);
    assert.match(stripVTControlCharacters(output), /Character › Style/);
    await key("\x1b[B", /> Status/);
    await key("\x1b[B", /> Endpoint/);
    await key("\r", /Enter keep edit/);
    await key("/other", /Endpoint +\S+\/other/);
    await key("\r", /Endpoint \*[\s\S]*Voice \* +Choose voice…/); // A voice belongs to its endpoint.
    await key("\x13", /Saved\./);
    await key("\x1b", /←→ tabs/);
    await key("\x1b", /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key("\r", /P vocabulary/);
    await key("p", /Choose a voice first\./);
    await key("\x1b", /Page 1\/1/);
    for (const retry of [false, true]) {
      await key("/test 1", /\/test 1/);
      await key("\r", /Question 1 of 1/);
      if (retry) {
        await key("wrong", /> wrong/);
        await key("\r", /Incorrect!/);
        assert.doesNotMatch(stripVTControlCharacters(output), /^ *word *$/m);
        await key("\r", /P vocabulary · S stop · Tab view details · Enter continue/);
        assert.match(stripVTControlCharacters(output), /^ *word *$/m);
        await key("p", /Choose a voice first\./);
        await key("\r", /Retry round 1 · question 1 of 1/);
        assert.doesNotMatch(stripVTControlCharacters(output), /Choose a voice/);
      }
      for (const retryKey of ["\t", "\b", "\x7f"]) {
        await key("mistake", /> mistake/);
        await key("\r", /Tab\/Backspace retry · Enter show answer/);
        assert.match(stripVTControlCharacters(output), /> mistake +Incorrect!/);
        assert.doesNotMatch(stripVTControlCharacters(output), /^ *word *$/m);
        await key(retryKey, /Enter submit/);
        assert.doesNotMatch(stripVTControlCharacters(output), /mistake|Incorrect!|Tab/);
      }
      await key("word", /> word/);
      await key("\r", /> word +Correct!/);
      await key("p", /Choose a voice first\./);
      await key("s", /Tab view details/);
      assert.doesNotMatch(stripVTControlCharacters(output), /Choose a voice/);
      await key("\t", /Enter continue · Esc back/);
      assert.match(stripVTControlCharacters(output), /^\s*word\s*$/m);
      assert.match(stripVTControlCharacters(output), retry ? /P vocabulary · S stop · Enter/ : /P play · S stop · Ctrl\+T star · Ctrl\+R review soon · Enter/);
      await key("p", /Choose a voice first\./);
      if (retry) {
        await key("\r", /0 of 1 right the first time/);
        assert.match(stripVTControlCharacters(output), /Missed words +Next test\s+> word +definition +in 7 days/);
        // One mistake: the word has the yellow of its tier. Its part of the progress line is red, because its first answer was wrong.
        // This terminal has full colors or only 16, depending on the system.
        assert.match(output, /\x1b\[(?:38;2;229;198;95|33)mword /);
        assert.match(output, /\x1b\[(?:38;2;255;138;128|97)m━━━/);
        await key("\r", /Review +Yellow/);
        await key("p", /Choose a voice first\./);
        await key("\x1b", /\+ Another test/);
      } else {
        await key("\x1b", /> word +Correct!/);
        await key("\r", /1 of 1 right the first time/);
        assert.match(stripVTControlCharacters(output), /No missed words\./);
      }
      await key("\x1b", /Page 1\/1/);
    }
    assert.equal(stderr, "");
    const verify = new VocabularyRepository(path);
    try {
      assert.equal(verify.getEntry(entry.id)?.testCount, 3);
      assert.equal(verify.getEntry(entry.id)?.errorCount, 1);
    } finally { verify.close(); }
  } finally {
    if (child.exitCode === null && child.signalCode === null) {
      const closed = once(child, "close");
      child.kill();
      await closed;
    }
    rmSync(directory, { recursive: true, force: true });
  }
});

test("the results show today's goal, open a missed word, and start another test", { timeout: 30_000 }, () => withTui(14, (repository) => {
  const workbook = repository.createWorkbook("Results");
  repository.updateWorkbookSettingsSections(workbook.id, { dailyGoal: 4 });
  for (let number = 1; number <= 7; number++) repository.addEntry(workbook.id, `word${number}`, `meaning${number}`);
}, async ({ key }) => {
  await key(ENTER, /Page 1\//);
  await key("/test 7", /test 7/);
  let text = await key(ENTER, /Question 1 of 7/);
  const typeAndSubmit = async (word: string, expected: RegExp) => {
    await key(word, new RegExp(`> ${word}`));
    return key(ENTER, expected);
  };
  const right = () => typeAndSubmit(text.match(/meaning(\d)/)![0].replace("meaning", "word"), /Correct!/); // Words come in any order.
  await right();
  for (let question = 2; question <= 7; question++) {
    await key(ENTER, new RegExp(`Question ${question} of 7`));
    await typeAndSubmit("wrong", /Incorrect!/);
    await key(ENTER, /Enter continue/);
  }
  for (let question = 1; question <= 6; question++) {
    text = await key(ENTER, new RegExp(`Retry round 1 · question ${question} of 6`));
    await right();
  }
  text = await key(ENTER, /1 of 7 right the first time/);
  assert.match(text, /Test finished - Results/);
  assert.match(text, /Today +7\/4 +━{20} +goal met/);
  assert.match(text, /^ +> word\d +meaning\d +in 7 days/m);
  assert.match(text, /Enter open · Esc back/);
  const missed = new Set(text.match(/word\d/g));
  for (let index = 2; index <= 6; index++) for (const word of (await key(DOWN, /^ +> word\d/m)).match(/word\d/g)!) missed.add(word);
  assert.equal(missed.size, 6);
  assert.match(await key(DOWN, /> \+ Another test/), /↑ more above\s[\s\S]*Enter start · Esc back/);
  await key(DOWN, /^ +> word\d/m); // Goes around the list.
  await key(UP, /> \+ Another test/);
  const last = (await key(UP, /^ +> word\d/m)).match(/> (word\d)/)![1];
  assert.match(await key(ENTER, /Review +Yellow · next test/), new RegExp(`^ +${last}`));
  await key(ESC, new RegExp(`> ${last}`));
  await key(DOWN, /> \+ Another test/);
  await key(ENTER, /Question 1 of 7/);
  assert.match(await leaveTest(key), /Today 7\/4/);
}));

test("a long answer is shown in full below its question, and moves nothing when it appears", { timeout: 30_000 }, () => withTui(36, (repository) => {
  const workbook = repository.createWorkbook("Long", "日本語", "JP", [{ position: 1, label: "English", languageCode: "EN" }, { position: 2, label: "Chinese", languageCode: "ZH" }]);
  repository.addEntry(workbook.id, "閉まる", "to close", ["to close", "关上"], presetAttributes(workbook, { example_sentence_1: `ドアが{閉まり}ます。 (${"The door closes. ".repeat(40)}That is all.)` }));
}, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/test 1", /\/test 1/);
  await key(ENTER, /Question 1 of 1/);
  const asked = await key("閉まる", /> 閉まる/);
  const answered = await key(ENTER, /Correct!/);
  assert.match(answered, /\n +閉まる *\n +关上 *\n *\n +ドアが閉まります。 *\n +The door closes\. [^…]*That is all\./);
  const rowOf = (page: string, text: RegExp) => page.split("\n").findIndex((line) => text.test(line));
  for (const text of [/Question 1 of 1/, /to close/, /> 閉まる/, /Esc leave/]) assert.equal(rowOf(answered, text), rowOf(asked, text), String(text));
}, 130));
