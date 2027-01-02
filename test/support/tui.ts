import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { stripVTControlCharacters } from "node:util";
import { VocabularyRepository } from "../../src/data/db.js";

export const UP = "\x1b[A"; export const DOWN = "\x1b[B"; export const RIGHT = "\x1b[C"; export const LEFT = "\x1b[D"; export const ESC = "\x1b"; export const ENTER = "\r";

export type Tui = {
  directory: string;
  /** Sends input, waits for the expected text, and checks that every frame fit the terminal. */
  key(input: string, expected: RegExp): Promise<string>;
  /** Sends input as separate chunks, the way a terminal may deliver a paste. */
  pieces(inputs: string[], expected: RegExp): Promise<string>;
  resize(rows: number, expected: RegExp): Promise<string>;
};

/** Leaves an unfinished test, and returns the word list. */
export async function leaveTest(key: Tui["key"]): Promise<string> {
  await key(ESC, /> Continue the test/);
  await key(DOWN, /> Leave/);
  return key(ENTER, /Page 1\//);
}

/** Code for `setup` that gives the app a voice. Every sound has a number and its text on the page, and takes `milliseconds`. Words that match `broken` cannot be played. */
export function fakeVoice(milliseconds: number, broken = /$^/): string {
  return `
    const { TtsRouter } = await import(${JSON.stringify(new URL("../../src/tts/tts.ts", import.meta.url).href)});
    const { TtsEngineStatusStore } = await import(${JSON.stringify(new URL("../../src/tts/tts-status.ts", import.meta.url).href)});
    let sounds = 0;
    TtsRouter.prototype.supports = (language) => language === "JP";
    Object.defineProperty(TtsEngineStatusStore.prototype, "playbackNotice", { value: undefined }); // Otherwise only Windows can play sounds.
    TtsRouter.prototype.speak = async ({ text, onStatus }) => {
      if (${broken}.test(text)) throw new Error("Connection refused");
      onStatus?.("Sound " + ++sounds + ": " + text);
      await new Promise((resolve) => setTimeout(resolve, ${milliseconds}));
    };
  `;
}

/** Runs the real app on a temporary database. `setup` is code that runs in its process first. */
export async function withTui(rows: number, seed: (repository: VocabularyRepository, directory: string) => void, run: (tui: Tui) => Promise<void>, columns = 80, setup = ""): Promise<void> {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-tui-"));
  const path = join(directory, "vocab.db");
  const repository = new VocabularyRepository(path);
  try { seed(repository, directory); } finally { repository.close(); }
  const source = `
    process.stdin.isTTY = true; process.stdin.setRawMode = () => {};
    process.stdout.isTTY = true; process.stdout.columns = ${columns}; process.stdout.rows = ${rows};
    process.on("message", (rows) => { process.stdout.rows = rows; process.stdout.emit("resize"); });
    ${setup}
    await import(${JSON.stringify(new URL("../../src/index.tsx", import.meta.url).href)});
  `;
  const child = spawn(process.execPath, ["--import", "tsx", "--input-type=module", "-e", source], {
    env: { ...process.env, LOCALAPPDATA: directory, XDG_CONFIG_HOME: directory, XDG_CACHE_HOME: directory, VOCAB_HELPER_DB_PATH: path, VOCAB_HELPER_PICTURES_PATH: join(directory, "pictures"), FORCE_COLOR: "3", TERM: "xterm-256color", CI: "false", NODE_NO_WARNINGS: "1" },
    stdio: ["pipe", "pipe", "pipe", "ipc"],
  });
  let height = rows; let output = ""; let stderr = "";
  child.stdout!.on("data", (chunk: Buffer) => { output += chunk.toString(); });
  child.stderr!.on("data", (chunk: Buffer) => { stderr += chunk.toString(); });
  async function frame(expected: RegExp): Promise<string> {
    const deadline = Date.now() + 10_000;
    while (!expected.test(stripVTControlCharacters(output))) {
      assert.equal(child.exitCode, null, `App exited: ${stderr}`);
      if (Date.now() > deadline) assert.fail(`Missing ${expected} at ${height} rows: ${stripVTControlCharacters(output)}\n${stderr}`);
      await delay(10);
    }
    await delay(60); // Let input subscriptions and throttled rendering settle.
    const start = Math.max(output.lastIndexOf("\x1b[G"), output.lastIndexOf("\x1b[H"));
    const text = stripVTControlCharacters(output.slice(start < 0 ? 0 : start + 3)).replace(/\n$/, "");
    assert.ok(text.split("\n").length < height, `Expected fewer than ${height} rows:\n${text}`);
    return text;
  }
  try {
    await frame(/VocabHelper/);
    await run({
      directory,
      async key(input, expected) {
        output = ""; child.stdin!.write(input);
        const text = await frame(expected);
        assert.ok(!output.includes("\x1b[2J"), `The whole terminal was repainted:\n${text}`);
        return text;
      },
      async pieces(inputs, expected) {
        output = "";
        // The app reads whatever has arrived, so a short wait keeps the chunks apart.
        for (const input of inputs) { child.stdin!.write(input); await delay(8); }
        return frame(expected);
      },
      async resize(next, expected) { output = ""; height = next; child.send(next); return frame(expected); },
    });
  } finally {
    if (child.exitCode === null && child.signalCode === null) { const closed = once(child, "close"); child.kill(); await closed; }
    rmSync(directory, { recursive: true, force: true });
  }
}
