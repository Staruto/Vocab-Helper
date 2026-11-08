import assert from "node:assert/strict";
import test from "node:test";
import { NullTtsProvider, RecordingTtsProvider, TtsRouter } from "./tts.js";
import { ttsHint, ttsTargetForKey } from "./tts-target.js";
import type { EntryRow, WorkbookRow } from "./db.js";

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
  assert.deepEqual(ttsTargetForKey(workbook, entry, "P"), { kind: "vocabulary", text: "猫" });
  assert.deepEqual(ttsTargetForKey(workbook, entry, "1"), { kind: "example", text: "A cat." });
  assert.deepEqual(ttsTargetForKey(workbook, entry, "2"), { kind: "example", text: "second" });
  assert.equal(ttsTargetForKey(workbook, entry, "3"), null);
  assert.equal(ttsTargetForKey(workbook, entry, "6"), null);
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

test("audio hint is gated by provider support", () => {
  assert.equal(ttsHint(workbook, (code) => code === "JP"), "P vocabulary | 1-5 examples | S stop");
  assert.equal(ttsHint(workbook, () => false), null);
});
