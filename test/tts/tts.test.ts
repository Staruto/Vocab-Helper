import assert from "node:assert/strict";
import test from "node:test";
import { NullTtsProvider, RecordingTtsProvider, TtsRouter } from "../../src/tts/tts.js";
import { ttsTargetForKey } from "../../src/tts/tts-target.js";
import type { EntryRow, WorkbookRow } from "../../src/data/db.js";
import { createTtsProviderCatalog } from "../../src/tts/tts-catalog.js";

const workbook = {
  vocabularyLanguageCode: "JP",
  metadataAttributes: [
    { key: "example_sentence_1", presetKey: "example_sentence_1", role: "optional", label: "Example 1", active: true },
    { key: "renamed_example", presetKey: "example_sentence_2", role: "optional", label: "Example 2", active: true },
    { key: "example_sentence_3", presetKey: "example_sentence_3", role: "optional", label: "Example 3", active: false },
  ],
} as unknown as WorkbookRow;
const entry = { vocabulary: "猫", attributes: { example_sentence_1: "A {cat}. (translation)", renamed_example: "second" } } as unknown as EntryRow;

test("TTS targets use vocabulary and active example presets while removing translations", () => {
  assert.deepEqual(ttsTargetForKey(workbook, entry, "P"), { kind: "vocabulary", text: "猫", words: [] });
  assert.deepEqual(ttsTargetForKey(workbook, entry, "1"), { kind: "example", text: "A cat.", words: [] });
  assert.deepEqual(ttsTargetForKey(workbook, entry, "2"), { kind: "example", text: "second", words: [] });
  assert.equal(ttsTargetForKey(workbook, entry, "3"), null);
  assert.equal(ttsTargetForKey(workbook, entry, "6"), null);
});

test("TTS targets tell where the word is and how it is read there", () => {
  const withKana = { ...workbook, metadataAttributes: [...workbook.metadataAttributes, { key: "kana", presetKey: "kana", role: "optional", label: "Kana", active: true }] } as unknown as WorkbookRow;
  const target = (vocabulary: string, kana: string, sentence: string, key: string) =>
    ttsTargetForKey(withKana, { vocabulary, attributes: { kana, example_sentence_1: sentence } } as unknown as EntryRow, key);
  assert.deepEqual(target("空く", "あく / すく", "", "p"), { kind: "vocabulary", text: "空く", words: [{ start: 0, end: 2, readings: ["あく", "すく"] }] });
  assert.deepEqual(target("火傷する", "やけどする", " 舌を{火傷しちゃった}。 (I burned my tongue.)", "1"),
    { kind: "example", text: "舌を火傷しちゃった。", words: [{ start: 2, end: 9, readings: ["やけどしちゃった"] }] });
  // Without marks, the word is found where the sentence has it as it is. A suffix is written without its mark there.
  assert.deepEqual(target("~様", "~さま", "お客様 (a customer)", "1"), { kind: "example", text: "お客様", words: [{ start: 2, end: 3, readings: ["さま"] }] });
  assert.deepEqual(target("開く", "あく", "窓が開きます。", "1"), { kind: "example", text: "窓が開きます。", words: [] });
});

test("TTS router selects providers and stops active playback", async () => {
  const japanese = new RecordingTtsProvider(["JP"]);
  const english = new RecordingTtsProvider(["EN"]);
  const router = new TtsRouter([japanese, english]);
  assert.equal(router.supports("JP"), true);
  assert.equal(router.supports("FR"), false);
  await router.speak({ languageCode: "JP", text: "猫" });
  assert.deepEqual(japanese.requests, [{ languageCode: "JP", text: "猫" }]);
  await router.speak({ languageCode: "EN", text: "cat" });
  assert.equal(japanese.stopCount, 1);
  assert.deepEqual(english.requests, [{ languageCode: "EN", text: "cat" }]);
  router.stop();
  assert.equal(english.stopCount, 1);
});

test("registered TTS catalog uses only the selected provider and resolves unknown IDs to NullTTS", async () => {
  const japanese = new RecordingTtsProvider(["JP"]);
  const english = new RecordingTtsProvider(["JP"]);
  const router = new TtsRouter([
    { id: "ja", label: "Japanese", provider: japanese },
    { id: "en", label: "English", provider: english },
    { id: "null", label: "Disabled", provider: new NullTtsProvider() },
  ], "missing");
  assert.equal(router.selectedProviderId, "null");
  assert.equal(router.supports("JP"), false);
  router.setSelectedProviderId("en");
  await router.speak({ languageCode: "JP", text: "猫" });
  assert.equal(japanese.requests.length, 0);
  assert.deepEqual(english.requests, [{ languageCode: "JP", text: "猫" }]);
  assert.deepEqual(router.getProviderOptions().map((option) => option.id), ["ja", "en", "null"]);
});

test("unavailable registered providers remain listed but do not support languages", () => {
  const provider = new RecordingTtsProvider(["JP"]);
  const router = new TtsRouter([{ id: "host", label: "Host", provider, available: false }, { id: "null", label: "Disabled", provider: new NullTtsProvider() }], "host");
  assert.deepEqual(router.getProviderOptions(), [{ id: "host", label: "Host", available: false }, { id: "null", label: "Disabled", available: true }]);
  assert.equal(router.supports("JP"), false);
});

test("unavailable selections fall back to Disabled and cannot replace the active provider", () => {
  const unavailable = new RecordingTtsProvider(["JP"]);
  const available = new RecordingTtsProvider(["JP"]);
  const router = new TtsRouter([
    { id: "unavailable", label: "Unavailable", provider: unavailable, available: false },
    { id: "null", label: "Disabled", provider: new NullTtsProvider() },
    { id: "available", label: "Available", provider: available, available: true },
  ], "unavailable");
  assert.equal(router.selectedProviderId, "null");
  assert.equal(router.setSelectedProviderId("unavailable"), "null");
  assert.equal(router.selectedProviderId, "null");
  assert.equal(router.setSelectedProviderId("available"), "available");
  assert.equal(router.setSelectedProviderId("unavailable"), "available");
});

test("provider options expose model hosting metadata", () => {
  const router = new TtsRouter([
    { id: "local", label: "Local", modelName: "Local model", hosting: "local", provider: new RecordingTtsProvider(["JP"]) },
    { id: "cloud", label: "Cloud", modelName: "Cloud model", hosting: "cloud", provider: new RecordingTtsProvider(["JP"]) },
  ]);
  assert.deepEqual(router.getProviderOptions(), [
    { id: "local", label: "Local", modelName: "Local model", hosting: "local", available: true },
    { id: "cloud", label: "Cloud", modelName: "Cloud model", hosting: "cloud", available: true },
  ]);
});

test("the application catalog lists supported engines and their hosting", () => {
  assert.deepEqual(createTtsProviderCatalog(undefined, "win32").map(({ id, modelName, hosting }) => ({ id, modelName, hosting })), [
    { id: "voicevox-ja", modelName: "VOICEVOX", hosting: "local" },
    { id: "aivisspeech-ja", modelName: "AivisSpeech", hosting: "local" },
    { id: "windows-sapi-ja", modelName: "Windows SAPI", hosting: "local" },
    { id: "azure-speech-ja", modelName: "Azure Speech", hosting: "cloud" },
    { id: "phonon-en", modelName: "Phonon", hosting: "local" },
    { id: "null", modelName: "Disabled", hosting: undefined },
  ]);
  assert.deepEqual(createTtsProviderCatalog(undefined, "linux").map(({ id }) => id), ["voicevox-ja", "aivisspeech-ja", "azure-speech-ja", "phonon-en", "null"]);
});

test("fallback uses the first available provider when Disabled is unavailable", () => {
  const router = new TtsRouter([
    { id: "null", label: "Disabled", provider: new NullTtsProvider(), available: false },
    { id: "unavailable", label: "Unavailable", provider: new RecordingTtsProvider(["JP"]), available: false },
    { id: "available", label: "Available", provider: new RecordingTtsProvider(["JP"]) },
  ], "unavailable");
  assert.equal(router.selectedProviderId, "available");
});

test("an engine that becomes unavailable stops and falls back to Disabled", async () => {
  let ready = true;
  const provider = new RecordingTtsProvider(["JP"]);
  const router = new TtsRouter([
    { id: "engine", label: "Engine", provider: Object.assign(provider, { isAvailable: () => ready }) },
    { id: "null", label: "Disabled", provider: new NullTtsProvider() },
  ], "engine");
  await router.speak({ languageCode: "JP", text: "hello" });
  ready = false;
  assert.equal(router.selectedProviderId, "null");
  assert.equal(provider.stopCount, 1);
  assert.equal(router.supports("JP"), false);
  await assert.rejects(router.speak({ languageCode: "JP", text: "hello" }), /No TTS provider supports/);
});
