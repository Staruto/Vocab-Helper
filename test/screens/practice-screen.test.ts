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
    await frame(/Selected: Practice keyboard test/);
    await key("\r", /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key("\r", /P vocabulary/);
    await key("p", /Played style 0/);
    await key("\x1b", /Page 1\/1/);
    await key("/setting", /\/setting/);
    await key("\r", /General +Attributes/);
    for (const section of [/Fields that every word/, /Organize tags/, /Default import file/, /Tier colors/, /Text-to-speech/]) {
      await key("\x1b[C", section);
    }
    await key("\x1b[B", /> Text-to-speech/);
    await key("\x1b[B", /> {3}VOICEVOX in use/);
    await key("c", /VOICEVOX settings +✓ in use/);
    assert.match(stripVTControlCharacters(output), /Character › Style/);
    await key("\x1b[B", /> Voice/);
    await key("\x12", /Choose voice…/);
    await key("\x1b[B", /> Speed/);
    await key("\x1b[B", /> Test voice/);
    await key("\r", /Choose a voice first\./);
    await key("\x1b", /Saved\./);
    await key("\x1b", /←\/→ tabs/);
    await key("\x1b", /Page 1\/1/);
    await key("/view 1", /\/view 1/);
    await key("\r", /P vocabulary/);
    await key("p", /Choose a voice first\./);
    await key("\x1b", /Page 1\/1/);
    for (const retry of [false, true]) {
      await key("/test 1", /\/test 1/);
      await key("\r", /Question 1\/1/);
      if (retry) {
        await key("wrong", /Answer:.*wrong/);
        await key("\r", /Incorrect!/);
        await key("\r", /Enter \/ Esc back/);
        await key("\r", /Retry round 1/);
      }
      for (const retryKey of ["\t", "\b", "\x7f"]) {
        await key("mistake", /Answer:.*mistake/);
        await key("\r", /Tab \/ Backspace retry/);
        assert.match(stripVTControlCharacters(output), /Answer:.*mistake/);
        assert.doesNotMatch(stripVTControlCharacters(output), /Review/);
        await key(retryKey, /Tab cycle meanings/);
        assert.doesNotMatch(stripVTControlCharacters(output), /mistake|Incorrect!/);
      }
      await key("word", /Answer:.*word/);
      await key("\r", /Tab view details/);
      await key("\t", /Enter \/ Esc back/);
      assert.match(stripVTControlCharacters(output), /^\s*word\s*$/m);
      assert.match(stripVTControlCharacters(output), retry ? /P vocabulary/ : /P\/1-5 play \| S stop \| Ctrl\+T star \| Ctrl\+R review soon \| Enter/);
      await key("p", /Choose a voice first\./);
      await key(retry ? "\r" : "\x1b", retry ? /Final initial-round score: 0\/1/ : /Final initial-round score: 1\/1/);
      await key("\r", /Page 1\/1/);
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
