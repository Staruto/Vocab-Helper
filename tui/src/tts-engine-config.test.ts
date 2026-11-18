import assert from "node:assert/strict";
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import {
  DEFAULT_AZURE_VOICE, DEFAULT_VOICEVOX_ENDPOINT, effectiveAzure, effectiveVoicevox,
  normalizeVoicevoxEndpoint, TtsEngineConfigStore,
} from "./tts-engine-config.js";

test("engine preferences override individual environment values and reset to inherited settings", async () => {
  const directory = await mkdtemp(join(tmpdir(), "vocabhelper-engine-config-"));
  try {
    const env = {
      VOCAB_HELPER_VOICEVOX_ENDPOINT: "http://localhost:50022/",
      VOCAB_HELPER_VOICEVOX_SPEAKER: "3",
      VOCAB_HELPER_AZURE_SPEECH_REGION: "JAPANEAST",
      VOCAB_HELPER_AZURE_SPEECH_VOICE: "ja-JP-AoiNeural",
      VOCAB_HELPER_AZURE_SPEECH_KEY: "example-key-never-persisted",
    };
    const store = new TtsEngineConfigStore(directory);
    assert.equal(effectiveVoicevox(store.preferences.voicevox, {}).endpoint, DEFAULT_VOICEVOX_ENDPOINT);
    assert.equal(effectiveAzure(store.preferences.azure, {}).voice, DEFAULT_AZURE_VOICE);
    assert.equal(effectiveVoicevox(store.preferences.voicevox, env).speaker, 3);
    const endpoint = "https://voicevox.example.test/proxy";
    const voice = { endpoint, character: "四国めたん", style: "あまあま", styleId: 0 };
    await store.save("voicevox", { endpoint: `${endpoint}/`, voice, speed: 1.4 });
    const azureDraft = { voice: "ja-JP-KeitaNeural", key: env.VOCAB_HELPER_AZURE_SPEECH_KEY };
    await store.save("azure", azureDraft);

    const reopened = new TtsEngineConfigStore(directory);
    assert.deepEqual(effectiveVoicevox(reopened.preferences.voicevox, env), { endpoint, voice, speaker: 0, speed: 1.4 });
    assert.deepEqual(effectiveAzure(reopened.preferences.azure, env), { region: "japaneast", voice: azureDraft.voice });
    assert.deepEqual(JSON.parse(await readFile(join(directory, "tts-azure.json"), "utf8")), { voice: azureDraft.voice });

    await reopened.save("voicevox", { voice, endpoint: "http://another.example.test" });
    assert.equal(effectiveVoicevox(reopened.preferences.voicevox, env).speaker, undefined);
    await reopened.save("voicevox", { voice });
    await reopened.save("azure", {});
    assert.deepEqual(effectiveVoicevox(reopened.preferences.voicevox, env), { endpoint: "http://localhost:50022", voice: undefined, speaker: 3, speed: 1 });
    assert.deepEqual(effectiveAzure(reopened.preferences.azure, env), { region: "japaneast", voice: "ja-JP-AoiNeural" });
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
    assert.deepEqual(store.preferences, { azure: {}, voicevox: { speed: 1.2 } });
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
  assert.equal(effectiveAzure({}, { VOCAB_HELPER_AZURE_SPEECH_REGION: "example.com/path" }).region, "");
});
