import assert from "node:assert/strict";
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import {
  DEFAULT_AZURE_VOICE, DEFAULT_VOICEVOX_ENDPOINT, effectiveAzure, effectivePhonon, effectiveVoicevox, NO_ENGINE_PREFERENCES,
  normalizePhononProgram, normalizeVoicevoxEndpoint, TtsEngineConfigStore,
} from "../../src/tts/tts-engine-config.js";

test("engine preferences persist explicit values and reset to built-in defaults", async () => {
  const directory = await mkdtemp(join(tmpdir(), "vocabhelper-engine-config-"));
  try {
    const store = new TtsEngineConfigStore(directory);
    assert.equal(effectiveVoicevox(store.preferences.voicevox).endpoint, DEFAULT_VOICEVOX_ENDPOINT);
    assert.equal(effectiveAzure(store.preferences.azure).voice, DEFAULT_AZURE_VOICE);
    assert.equal(effectiveVoicevox(store.preferences.voicevox).speaker, undefined);
    const endpoint = "https://voicevox.example.test/proxy";
    const voice = { endpoint, character: "四国めたん", style: "あまあま", styleId: 0 };
    await store.save("voicevox", { endpoint: `${endpoint}/`, voice, speed: 1.4 });
    const azureDraft = { region: "JAPANEAST", voice: "ja-JP-KeitaNeural", key: "example-key-never-persisted" };
    await store.save("azure", azureDraft);

    const reopened = new TtsEngineConfigStore(directory);
    assert.deepEqual(effectiveVoicevox(reopened.preferences.voicevox), { endpoint, voice, speaker: 0, speed: 1.4 });
    assert.deepEqual(effectiveAzure(reopened.preferences.azure), { region: "japaneast", voice: azureDraft.voice });
    assert.deepEqual(JSON.parse(await readFile(join(directory, "tts-azure.json"), "utf8")), { region: "japaneast", voice: azureDraft.voice });

    await reopened.save("voicevox", { voice, endpoint: "http://another.example.test" });
    assert.equal(effectiveVoicevox(reopened.preferences.voicevox).speaker, undefined);
    await reopened.save("voicevox", { voice });
    await reopened.save("azure", { region: " " });
    assert.deepEqual(effectiveVoicevox(reopened.preferences.voicevox), { endpoint: DEFAULT_VOICEVOX_ENDPOINT, voice: undefined, speaker: undefined, speed: 1 });
    assert.deepEqual(effectiveAzure(reopened.preferences.azure), { region: "", voice: DEFAULT_AZURE_VOICE });
  } finally { await rm(directory, { recursive: true, force: true }); }
});

test("AivisSpeech and Phonon keep their own settings", async () => {
  const directory = await mkdtemp(join(tmpdir(), "vocabhelper-engine-config-"));
  try {
    const store = new TtsEngineConfigStore(directory);
    assert.deepEqual(effectiveVoicevox(store.preferences.aivis, "aivis"), { endpoint: "http://127.0.0.1:10101", voice: undefined, speaker: undefined, speed: 1 });
    assert.deepEqual(effectivePhonon(store.preferences.phonon), { program: "ptts", voice: "Harper" });
    const voice = { endpoint: "http://127.0.0.1:10101", character: "morioki", style: "ノーマル", styleId: 497929760 };
    await store.save("aivis", { voice, speed: 0.9 });
    await store.save("phonon", { program: ' "C:\\Tools\\ptts\\ptts.exe" ', voice: "Maeve" });
    await assert.rejects(store.save("aivis", { speed: 3 }), /Choose the AivisSpeech speed/);
    await assert.rejects(store.save("phonon", { program: " " }), /Enter the path of Phonon's program/);

    const { preferences } = new TtsEngineConfigStore(directory);
    assert.deepEqual(preferences, { ...NO_ENGINE_PREFERENCES, aivis: { voice, speed: 0.9 }, phonon: { program: "C:\\Tools\\ptts\\ptts.exe", voice: "Maeve" } });
    assert.equal(effectiveVoicevox(preferences.aivis, "aivis").speaker, 497929760);
    assert.deepEqual((await readdir(directory)).sort(), ["tts-aivisspeech.json", "tts-phonon.json"]);
    assert.equal(normalizePhononProgram("ptts"), "ptts");
  } finally { await rm(directory, { recursive: true, force: true }); }
});

test("engine preference failures keep saved state and clean up temporary writes", async () => {
  const directory = await mkdtemp(join(tmpdir(), "vocabhelper-engine-config-"));
  try {
    const invalidPath = join(directory, "tts-azure.json");
    await mkdir(invalidPath);
    const store = new TtsEngineConfigStore(directory);
    assert.equal(store.hasLoadError("azure"), true);
    await store.save("voicevox", { speed: 1.2 });
    await assert.rejects(store.save("azure", { region: "japaneast" }), /Could not save/);
    await assert.rejects(store.save("voicevox", { endpoint: "https://user:password@example.test" }), /without credentials/);
    assert.deepEqual(store.preferences, { ...NO_ENGINE_PREFERENCES, voicevox: { speed: 1.2 } });
    assert.deepEqual((await readdir(directory)).sort(), ["tts-azure.json", "tts-voicevox.json"]);
    assert.deepEqual(JSON.parse(await readFile(join(directory, "tts-voicevox.json"), "utf8")), { speed: 1.2 });
    await rm(invalidPath, { recursive: true });
    await writeFile(invalidPath, "{ invalid JSON");
    const repaired = new TtsEngineConfigStore(directory);
    assert.equal(repaired.hasLoadError("azure"), true);
    await repaired.save("azure", { region: "JAPANEAST" });
    assert.equal(repaired.hasLoadError("azure"), false);
    assert.equal(new TtsEngineConfigStore(directory).preferences.azure.region, "japaneast");
  } finally { await rm(directory, { recursive: true, force: true }); }
});

test("engine addresses reject credentials and Azure hostname injection", () => {
  assert.equal(normalizeVoicevoxEndpoint("https://voice.example.test/api/"), "https://voice.example.test/api");
  for (const endpoint of ["file:///etc/passwd", "https://voice.example.test?token=value", "https://user@voice.example.test", "http:\\localhost"]) {
    assert.throws(() => normalizeVoicevoxEndpoint(endpoint), /Enter an HTTP/);
  }
});
