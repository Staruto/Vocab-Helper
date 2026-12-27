import assert from "node:assert/strict";
import test from "node:test";
import { WindowsJapaneseTtsProvider } from "../../src/tts/providers/windows-japanese-tts.js";
import { classifyTtsFailure } from "../../src/tts/tts-requests.js";
import { TtsSessionToken } from "../../src/tts/tts.js";

test("Windows Japanese capability is platform and language specific", () => {
  assert.equal(new WindowsJapaneseTtsProvider({ platform: "win32" }).supports("JP"), true);
  assert.equal(new WindowsJapaneseTtsProvider({ platform: "win32" }).supports("EN"), false);
  assert.equal(new WindowsJapaneseTtsProvider({ platform: "linux" }).supports("JP"), false);
});

test("SAPI checks the installed voice and sends synthesized WAV to stdout", async () => {
  const text = "猫's line\n\"quoted\"";
  const scripts: string[] = [];
  const wav = Buffer.from("524946462600000057415645666d74201000000001000100c05d000080bb00000200100064617461020000000000", "hex");
  const provider = new WindowsJapaneseTtsProvider({
    platform: "win32",
    runPowerShell: async (command, args, options) => {
      assert.equal(command, "powershell.exe");
      assert.equal(options.windowsHide, true);
      assert.deepEqual(args.slice(0, 3), ["-NoProfile", "-NonInteractive", "-EncodedCommand"]);
      scripts.push(Buffer.from(args[3]!, "base64").toString("utf16le"));
      return scripts.length === 1 ? Buffer.alloc(0) : wav;
    },
  });
  const signal = new AbortController().signal;
  await provider.check(signal);
  const result = await provider.synthesize({ languageCode: "JP", text }, new TtsSessionToken(1, signal, () => true));
  assert.match(scripts[0]!, /GetInstalledVoices[\s\S]*Enabled[\s\S]*ja-JP[\s\S]*SelectVoice/);
  assert.doesNotMatch(scripts[0]!, /\.Speak\(/);
  assert.match(scripts[1]!, /SetOutputToWaveStream[\s\S]*OpenStandardOutput/);
  assert.equal(scripts[1]!.includes(text), false);
  assert.equal(scripts[1]!.includes(Buffer.from(text, "utf8").toString("base64")), true);
  assert.deepEqual(result.data, wav);
  assert.equal(provider.cacheAudio, false);
});

test("SAPI distinguishes missing voices, engine failures, and cancellation", async () => {
  const controller = new AbortController();
  const provider = new WindowsJapaneseTtsProvider({ platform: "win32", runPowerShell: async () => {
    throw Object.assign(new Error("private console output"), { code: 20 });
  } });
  await assert.rejects(provider.check(controller.signal), (error: unknown) => {
    const failure = classifyTtsFailure(error);
    assert.equal(failure.state, "not-configured");
    assert.match(failure.hint!, /Install a Japanese speech voice/);
    return true;
  });
  const failing = new WindowsJapaneseTtsProvider({ platform: "win32", runPowerShell: async () => {
    throw new Error("private console output");
  } });
  await assert.rejects(failing.check(controller.signal), { message: "Windows SAPI voice check failed." });
  const pending = new WindowsJapaneseTtsProvider({ platform: "win32", runPowerShell: async (_command, _args, { signal }) =>
    new Promise((_, reject) => signal?.addEventListener("abort", () => reject(signal.reason), { once: true })),
  });
  const check = pending.check(controller.signal);
  controller.abort();
  await assert.rejects(check, { name: "AbortError" });
});
