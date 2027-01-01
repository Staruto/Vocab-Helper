import assert from "node:assert/strict";
import test from "node:test";
import { AzureSpeechJapaneseTtsProvider } from "../../src/tts/providers/azure-speech-ja-tts.js";
import { listVoicevoxCharacters, VoicevoxJapaneseTtsProvider } from "../../src/tts/providers/voicevox-ja-tts.js";
import { TtsRouter, TtsSessionToken } from "../../src/tts/tts.js";
import { AZURE_SPEECH_JA_PROVIDER_ID, createTtsProviderCatalog, createTtsVoicePreview, VOICEVOX_JA_PROVIDER_ID } from "../../src/tts/tts-catalog.js";
import { TtsCache } from "../../src/tts/tts-cache.js";
import { NO_ENGINE_PREFERENCES, type EnginePreferences } from "../../src/tts/tts-engine-config.js";

const wave = Buffer.from("524946462600000057415645666d74201000000001000100c05d000080bb00000200100064617461020000000000", "hex");

function token(): TtsSessionToken {
  const controller = new AbortController();
  return new TtsSessionToken(1, controller.signal, () => true);
}

test("VOICEVOX performs audio_query then synthesis and returns WAV bytes", async () => {
  const calls: Array<{ url: string; init?: RequestInit }> = [];
  const provider = new VoicevoxJapaneseTtsProvider({ endpoint: "http://localhost:50021", speaker: 3, speedScale: 1.2, fetch: async (url, init) => {
    calls.push({ url: String(url), init });
    return calls.length === 1 ? Response.json({ accent_phrases: [] }) : new Response(wave);
  } });
  const audio = await provider.synthesize({ languageCode: "JP", text: "猫" }, token());
  assert.deepEqual(Buffer.from(audio.data), wave);
  assert.match(calls[0]!.url, /audio_query\?text=%E7%8C%AB&speaker=3/);
  assert.match(calls[1]!.url, /synthesis\?speaker=3/);
  assert.equal(calls[1]!.init?.method, "POST");
  assert.deepEqual(JSON.parse(String(calls[1]!.init?.body)), { accent_phrases: [], speedScale: 1.2 });
  assert.equal(provider.isAvailable(), true);
});

test("Azure Speech escapes SSML and never exposes its key in errors", async () => {
  const secret = "super-secret-key";
  let init: RequestInit | undefined;
  const provider = new AzureSpeechJapaneseTtsProvider({ key: secret, region: "japaneast", fetch: async (_url, request) => {
    init = request;
    return new Response(wave);
  } });
  const audio = await provider.synthesize({ languageCode: "JP", text: "<猫 & 犬>" }, token());
  assert.deepEqual(Buffer.from(audio.data), wave);
  assert.match(String(init?.body), /&lt;猫 &amp; 犬&gt;/);
  assert.equal((init?.headers as Record<string, string>)["Ocp-Apim-Subscription-Key"], secret);
  assert.equal(init?.redirect, "manual");

  const failing = new AzureSpeechJapaneseTtsProvider({ key: secret, region: "japaneast", fetch: async () => { throw new Error(`request leaked ${secret}`); } });
  await assert.rejects(failing.synthesize({ languageCode: "JP", text: "猫" }, token()), { message: "Azure Speech synthesis failed." });
});

test("VOICEVOX groups talk and streaming talk styles under characters", async () => {
  const signal = new AbortController().signal;
  const characters = await listVoicevoxCharacters("http://localhost:50021/", signal, async (url) => {
    assert.equal(url, "http://localhost:50021/speakers");
    return Response.json([
      { name: "四国めたん", styles: [{ id: 2, name: "ノーマル" }, { id: 0, name: "あまあま", type: "streaming_talk" }, { id: 9, name: "歌", type: "sing" }] },
      { name: "ずんだもん", styles: [{ id: 3, name: "ノーマル", type: "talk" }, { id: 4, name: "\x1b[2J" }] },
    ]);
  });
  assert.deepEqual(characters, [
    { name: "四国めたん", styles: [{ id: 2, name: "ノーマル" }, { id: 0, name: "あまあま" }] },
    { name: "ずんだもん", styles: [{ id: 3, name: "ノーマル" }] },
  ]);
  await assert.rejects(listVoicevoxCharacters("http://localhost:50021", signal, async () => new Response(null, { status: 503 })), /Could not load voices/);
});

test("VOICEVOX cache descriptors distinguish endpoint, style, and speed", () => {
  const base = { endpoint: "http://localhost:50021", speaker: 3, speedScale: 1 };
  const variants = [base, { ...base, endpoint: "http://localhost:50022" }, { ...base, speaker: 2 }, { ...base, speedScale: 1.1 }];
  const descriptors = variants.map((options) => JSON.stringify(new VoicevoxJapaneseTtsProvider(options).cacheDescriptor()));
  assert.equal(new Set(descriptors).size, variants.length);
});

test("test playback uses draft settings, bypasses the cache, and cancels in-flight synthesis", async (t) => {
  let queries = 0;
  let plays = 0;
  const endpoint = "http://preview.example.test";
  let requestSignal: AbortSignal | null | undefined;
  t.mock.method(globalThis, "fetch", async (url: string, init: RequestInit) => {
    assert.match(url, /^http:\/\/preview\.example\.test\//);
    assert.match(url, /speaker=0/);
    if (url.includes("/audio_query?")) {
      queries++;
      if (queries === 3) {
        requestSignal = init.signal;
        return new Promise<Response>((_, reject) => requestSignal!.addEventListener("abort", () => reject(requestSignal!.reason), { once: true }));
      }
      return Response.json({ speedScale: 1 });
    }
    assert.deepEqual(JSON.parse(String(init.body)), { speedScale: 1.4 });
    return new Response(wave);
  });
  const preview = createTtsVoicePreview("voicevox", {
    ...NO_ENGINE_PREFERENCES, voicevox: { endpoint, voice: { endpoint, character: "四国めたん", style: "あまあま", styleId: 0 }, speed: 1.4 },
  }, {
    async play() { plays++; },
    stop() {},
  });
  await preview.play();
  await preview.play();
  const pending = preview.play();
  preview.stop();
  await pending;
  assert.equal(queries, 3);
  assert.equal(plays, 2);
  assert.equal(requestSignal?.aborted, true);
});

test("AivisSpeech answers like VOICEVOX, with its own address, voice, name and saved sounds", async (t) => {
  const voice = { endpoint: "http://127.0.0.1:10101", character: "morioki", style: "ノーマル", styleId: 497929760 };
  const preferences = { ...NO_ENGINE_PREFERENCES, aivis: { voice } };
  const urls: string[] = [];
  t.mock.method(globalThis, "fetch", async (url: string) => {
    urls.push(url);
    return url.includes("/audio_query?") ? Response.json({ speedScale: 1 }) : new Response(wave);
  });
  let plays = 0;
  const player = { async play() { plays++; }, stop() {} };
  await createTtsVoicePreview("aivis", preferences, player).play();
  assert.equal(plays, 1);
  assert.match(urls[0], /^http:\/\/127\.0\.0\.1:10101\/audio_query\?.*speaker=497929760$/);
  assert.equal(urls[1], "http://127.0.0.1:10101/synthesis?speaker=497929760");
  assert.throws(() => createTtsVoicePreview("voicevox", preferences, player), /Choose a voice first/);

  const provider = new VoicevoxJapaneseTtsProvider({ engine: "aivis", speaker: 1, fetch: async () => { throw Object.assign(new Error(), { code: "ECONNREFUSED" }); } });
  assert.deepEqual(provider.cacheDescriptor(), { voice: "1", model: '["aivis","http://127.0.0.1:10101",1]', format: "wav" });
  await assert.rejects(provider.synthesize({ languageCode: "EN", text: "cat" }, token()), /AivisSpeech does not support/);
  await assert.rejects(listVoicevoxCharacters("http://127.0.0.1:10101", new AbortController().signal, async () => Response.json([]), "aivis"), /AivisSpeech returned no speech voices/);
});

test("test playback applies the same draft validation as Save", () => {
  assert.throws(() => createTtsVoicePreview("azure", { ...NO_ENGINE_PREFERENCES, azure: { region: "japaneast", voice: " " } }), /Enter an Azure voice name/);
  assert.throws(() => createTtsVoicePreview("voicevox", { ...NO_ENGINE_PREFERENCES, voicevox: { endpoint: "garbage" } }), /Enter an HTTP or HTTPS endpoint/);
});

test("providers accurately report missing configuration", () => {
  assert.equal(new VoicevoxJapaneseTtsProvider({ endpoint: "", speaker: "" }).isAvailable(), false);
  assert.equal(new AzureSpeechJapaneseTtsProvider({ key: "", region: "" }).isAvailable(), false);
});

test("preview and playback reject incomplete settings before cache lookup or synthesis", async (t) => {
  t.mock.property(process, "env", {
    ...process.env,
    VOCAB_HELPER_VOICEVOX_ENDPOINT: "http://retired.example.test",
    VOCAB_HELPER_VOICEVOX_SPEAKER: "3",
    VOCAB_HELPER_AZURE_SPEECH_REGION: "eastus",
    VOCAB_HELPER_AZURE_SPEECH_VOICE: "ja-JP-AoiNeural",
    VOCAB_HELPER_AZURE_SPEECH_KEY: " ",
  });
  const fetch = t.mock.method(globalThis, "fetch", async () => { throw new Error("Unexpected synthesis"); });
  const cache = new TtsCache();
  const lookup = t.mock.method(cache, "get", async () => null);
  const audioPlayer = { async play() { assert.fail("Unexpected playback"); }, stop() {} };
  const cases: { engine: keyof EnginePreferences; preferences: Partial<EnginePreferences>; message: string }[] = [
    { engine: "voicevox", preferences: {}, message: "Choose a voice first." },
    {
      engine: "voicevox",
      preferences: { voicevox: { voice: { endpoint: "http://previous.example.test", styleId: 0, character: "Character", style: "Style" } } },
      message: "Choose a voice first.",
    },
    { engine: "azure", preferences: {}, message: "Set an Azure region first. Azure Speech key missing." },
    { engine: "azure", preferences: { azure: { region: "  " } }, message: "Set an Azure region first. Azure Speech key missing." },
    { engine: "azure", preferences: { azure: { region: "japaneast" } }, message: "Azure Speech key missing." },
  ];
  for (const { engine, preferences: changed, message } of cases) {
    const preferences = { ...NO_ENGINE_PREFERENCES, ...changed };
    const id = engine === "azure" ? AZURE_SPEECH_JA_PROVIDER_ID : VOICEVOX_JA_PROVIDER_ID;
    const router = new TtsRouter(createTtsProviderCatalog(preferences), id, { cache, audioPlayer });
    assert.equal(router.selectedProviderId, "null");
    assert.equal(router.supports("JP"), true);
    assert.equal(router.supports("EN"), true);
    assert.throws(() => createTtsVoicePreview(engine, preferences, audioPlayer), { message });
    await assert.rejects(router.speak({ languageCode: "JP", text: "猫" }), { message });
    router.setSelectedProviderId("null");
    assert.equal(router.supports("JP"), false);
    assert.equal(router.supports("EN"), false);
  }
  assert.equal(fetch.mock.callCount(), 0);
  assert.equal(lookup.mock.callCount(), 0);

  const voicevox = new VoicevoxJapaneseTtsProvider();
  assert.deepEqual(voicevox.cacheDescriptor(), { voice: "", model: '["voicevox","http://127.0.0.1:50021",1]', format: "wav" });
  assert.equal(voicevox.getConfigurationError(), "Choose a voice first.");
  const azure = new AzureSpeechJapaneseTtsProvider({ key: "configured" });
  assert.equal(azure.cacheDescriptor().voice, "ja-JP-NanamiNeural");
  assert.equal(azure.getConfigurationError(), "Set an Azure region first.");
});
