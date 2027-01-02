import assert from "node:assert/strict";
import { existsSync } from "node:fs";
import { writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import test from "node:test";
import { listPhononVoices, PhononTtsProvider, type RunPhonon } from "../../src/tts/providers/phonon-en-tts.js";
import { createTtsProviderCatalog, VOICEVOX_JA_PROVIDER_ID } from "../../src/tts/tts-catalog.js";
import { NO_ENGINE_PREFERENCES } from "../../src/tts/tts-engine-config.js";
import { classifyTtsFailure } from "../../src/tts/tts-requests.js";
import { NullTtsProvider, TtsRouter, TtsSessionToken } from "../../src/tts/tts.js";
import { RecordingTtsProvider } from "../support/tts.js";

const wave = Buffer.from("524946462600000057415645666d74201000000001000100c05d000080bb00000200100064617461020000000000", "hex");
const fails = (error: object): RunPhonon => async () => { throw Object.assign(new Error("Command failed"), error); };

function token(controller = new AbortController()): TtsSessionToken {
  return new TtsSessionToken(1, controller.signal, () => true);
}

test("Phonon writes each text to a file of its own, and removes it after reading", async () => {
  const calls: { program: string; args: string[] }[] = [];
  const provider = new PhononTtsProvider({ program: "C:\\Tools\\ptts.exe", voice: "Maeve", async run(program, args) {
    calls.push({ program, args });
    await writeFile(args[args.indexOf("-o") + 1], wave);
    return "";
  } });
  assert.ok(["EN", "en-US"].every((language) => provider.supports(language)));
  assert.ok(!["JP", "ENG", ""].some((language) => provider.supports(language)));
  assert.deepEqual((await provider.synthesize({ languageCode: "EN", text: "-able" }, token())).data, wave);
  await provider.check(new AbortController().signal);
  const [{ program, args }, check] = calls;
  const path = args[args.indexOf("-o") + 1];
  assert.equal(program, "C:\\Tools\\ptts.exe");
  assert.deepEqual(args, ["--lang", "en", "--quant", "q8", "--voice", "Maeve", "-o", path, "--", "-able"]);
  assert.equal(check.args.at(-1), "Hi.");
  assert.notEqual(check.args[check.args.indexOf("-o") + 1], path);
  assert.equal(existsSync(dirname(path)), false);
  assert.notDeepEqual(provider.cacheDescriptor(), new PhononTtsProvider().cacheDescriptor());
});

test("Phonon says what is wrong: not installed, an unknown voice, a broken sound, or its own error", async () => {
  const failure = async (run: RunPhonon) => classifyTtsFailure(await new PhononTtsProvider({ run }).check(new AbortController().signal).then(() => undefined, (error: unknown) => error));
  assert.deepEqual(await failure(fails({ code: "ENOENT" })), { state: "not-configured", detail: "Phonon was not found.", hint: "Install it, then set its program in Settings › TTS." });
  assert.deepEqual(await failure(fails({ code: 1, stderr: "Error: no voice 'Nobody': the model has Harper\n" })), { state: "rejected", detail: "Phonon does not have the selected voice." });
  assert.deepEqual(await failure(fails({ code: 1, stderr: "loading\r\nError: cannot reach huggingface.co\r\n" })), { state: "error", detail: "Phonon failed. Error: cannot reach huggingface.co" });
  assert.deepEqual(await failure(fails({ code: 1, stderr: "" })), { state: "error", detail: "Phonon failed." });
  assert.deepEqual(await failure(async () => ""), { state: "error", detail: "Phonon returned invalid WAV audio." });
  // The real program runner, with a program that is not there.
  await assert.rejects(new PhononTtsProvider({ program: "vocabhelper-no-such-program" }).check(new AbortController().signal), /Phonon was not found/);
});

test("stopping ends the running program", async () => {
  const controller = new AbortController();
  const provider = new PhononTtsProvider({ run: (_program, _args, { signal }) => new Promise((_resolve, reject) => {
    signal!.addEventListener("abort", () => reject(signal!.reason));
    controller.abort(new Error("stopped"));
  }) });
  await assert.rejects(provider.synthesize({ languageCode: "EN", text: "cat" }, token(controller)), /stopped/);
});

test("the voice list has the English voices with what they sound like", async () => {
  const signal = new AbortController().signal;
  const list = "Harper\ten\tid1\tModern, confident and friendly voice.\r\nNoa\tes\tid2\tA glossy voice.\r\nPlain\ten\t-\t-\r\n";
  assert.deepEqual(await listPhononVoices("ptts", signal, async (_program, args) => { assert.deepEqual(args, ["--list-voices"]); return list; }),
    [{ name: "Harper", description: "Modern, confident and friendly voice." }, { name: "Plain", description: "" }]);
  await assert.rejects(listPhononVoices("ptts", signal, async () => "Noa\tes\tid2\tA voice."), /no English voices/);
  await assert.rejects(listPhononVoices("ptts", signal, fails({ code: "ENOENT" })), /Phonon was not found/);
});

test("English goes to its own engine, and everything else to the chosen one", async () => {
  const japanese = new RecordingTtsProvider(["JP"]);
  const english = new RecordingTtsProvider(["EN"]);
  const router = new TtsRouter([
    { id: "japanese", label: "Japanese", provider: japanese },
    { id: "english", label: "English", automatic: true, provider: english },
    { id: "null", label: "Disabled", provider: new NullTtsProvider() },
  ], "japanese");
  await router.speak({ languageCode: "EN", text: "cat" });
  await router.speak({ languageCode: "JP", text: "猫" });
  assert.deepEqual([japanese, english].map(({ requests }) => requests.map(({ text }) => text)), [["猫"], ["cat"]]);
  assert.equal(router.supports("DE"), false);
  router.setSelectedProviderId("gone"); // Saved on another computer, for example.
  assert.deepEqual(["JP", "EN"].map((language) => router.supports(language)), [false, true]);
  router.setSelectedProviderId("null");
  assert.deepEqual(["JP", "EN"].map((language) => router.supports(language)), [false, false]);

  const catalog = new TtsRouter(createTtsProviderCatalog(NO_ENGINE_PREFERENCES, "linux"), VOICEVOX_JA_PROVIDER_ID);
  assert.equal(catalog.supports("EN"), true);
  assert.equal(catalog.configurationErrorForLanguage("EN"), undefined);
});
