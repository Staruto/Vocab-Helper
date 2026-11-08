import { EventEmitter } from "node:events";
import type { SpawnOptions } from "node:child_process";
import assert from "node:assert/strict";
import test from "node:test";
import { WindowsJapaneseTtsProvider, type TtsProcess, type TtsProcessRunner } from "./windows-japanese-tts.js";

class FakeProcess extends EventEmitter implements TtsProcess {
  killed = false;

  kill(): boolean {
    this.killed = true;
    return true;
  }

  complete(code: number | null = 0): void {
    this.emit("close", code, code === null ? "SIGTERM" : null);
  }
}

function runnerFor(processes: FakeProcess[], calls: Array<{ command: string; args: string[]; options: SpawnOptions }>): TtsProcessRunner {
  return (command, args, options) => {
    const child = new FakeProcess();
    processes.push(child);
    calls.push({ command, args, options });
    return child;
  };
}

test("Windows Japanese capability is platform and language specific", () => {
  assert.equal(new WindowsJapaneseTtsProvider({ platform: "win32" }).supports("JP"), true);
  assert.equal(new WindowsJapaneseTtsProvider({ platform: "win32" }).supports("EN"), false);
  assert.equal(new WindowsJapaneseTtsProvider({ platform: "linux" }).supports("JP"), false);
});

test("speech invocation uses an encoded SAPI script and passes text safely", async () => {
  const processes: FakeProcess[] = [];
  const calls: Array<{ command: string; args: string[]; options: SpawnOptions }> = [];
  const provider = new WindowsJapaneseTtsProvider({ platform: "win32", processRunner: runnerFor(processes, calls) });
  const text = "猫's line\n\"quoted\"";
  const speaking = provider.speak({ languageCode: "JP", text });
  assert.equal(calls[0].command, "powershell.exe");
  assert.equal(calls[0].options.shell, false);
  assert.equal(calls[0].args[4], "-EncodedCommand");
  const script = Buffer.from(calls[0].args[5], "base64").toString("utf16le");
  assert.match(script, /Add-Type -AssemblyName System\.Speech/);
  assert.match(script, /SpeechSynthesizer/);
  assert.match(script, /GetInstalledVoices/);
  assert.match(script, /Culture\.Name.*ja-JP/);
  assert.equal(script.includes(text), false);
  processes[0].complete();
  await speaking;
});

test("nonzero completion rejects and stopping replaces active playback safely", async () => {
  const processes: FakeProcess[] = [];
  const calls: Array<{ command: string; args: string[]; options: SpawnOptions }> = [];
  const provider = new WindowsJapaneseTtsProvider({ platform: "win32", processRunner: runnerFor(processes, calls) });
  const failed = provider.speak({ languageCode: "JP", text: "one" });
  processes[0].complete(3);
  await assert.rejects(failed, /code 3/);

  const first = provider.speak({ languageCode: "JP", text: "first" });
  const second = provider.speak({ languageCode: "JP", text: "second" });
  assert.equal(processes[1].killed, true);
  provider.stop();
  provider.stop();
  processes[2].complete(0);
  await Promise.all([first, second]);
  const third = provider.speak({ languageCode: "JP", text: "third" });
  processes[3].complete(0);
  await third;
});

