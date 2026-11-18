import assert from "node:assert/strict";
import test from "node:test";
import { AzureSpeechJapaneseTtsProvider } from "./azure-speech-ja-tts.js";
import { VoicevoxJapaneseTtsProvider } from "./voicevox-ja-tts.js";
import { TtsRouter, TtsSessionToken } from "./tts.js";

function token(): TtsSessionToken {
  const controller = new AbortController();
  return new TtsSessionToken(1, controller.signal, () => true);
}

test("VOICEVOX performs audio_query then synthesis and returns WAV bytes", async () => {
  const calls: Array<{ url: string; init?: RequestInit }> = [];
  const provider = new VoicevoxJapaneseTtsProvider({ endpoint: "http://localhost:50021", speaker: 3, fetch: async (url, init) => {
    calls.push({ url: String(url), init });
    return calls.length === 1 ? new Response('{"accent_phrases":[]}', { status: 200 }) : new Response(new Uint8Array([1, 2]), { status: 200 });
  } });
  const audio = await provider.synthesize({ languageCode: "JP", text: "猫" }, token());
  assert.deepEqual(Array.from(audio.data), [1, 2]);
  assert.match(calls[0]!.url, /audio_query\?text=%E7%8C%AB&speaker=3/);
  assert.match(calls[1]!.url, /synthesis\?speaker=3/);
  assert.equal(calls[1]!.init?.method, "POST");
  assert.equal(provider.isAvailable(), true);
});

test("Azure Speech escapes SSML and never exposes its key in errors", async () => {
  const secret = "super-secret-key";
  let init: RequestInit | undefined;
  const provider = new AzureSpeechJapaneseTtsProvider({ key: secret, region: "japaneast", fetch: async (_url, request) => {
    init = request;
    return new Response(new Uint8Array([3, 4]), { status: 200 });
  } });
  const audio = await provider.synthesize({ languageCode: "JP", text: "<猫 & 犬>" }, token());
  assert.deepEqual(Array.from(audio.data), [3, 4]);
  assert.match(String(init?.body), /&lt;猫 &amp; 犬&gt;/);
  assert.equal((init?.headers as Record<string, string>)["Ocp-Apim-Subscription-Key"], secret);

  const failing = new AzureSpeechJapaneseTtsProvider({ key: secret, region: "japaneast", fetch: async () => { throw new Error(`request leaked ${secret}`); } });
  await assert.rejects(failing.synthesize({ languageCode: "JP", text: "猫" }, token()), (error: Error) => !error.message.includes(secret) && error.message.includes("[redacted]"));
});

test("providers accurately report missing configuration", () => {
  assert.equal(new VoicevoxJapaneseTtsProvider({ endpoint: "", speaker: "" }).isAvailable(), false);
  assert.equal(new AzureSpeechJapaneseTtsProvider({ key: "", region: "" }).isAvailable(), false);
});

test("Azure reports a missing key in the catalog and keeps other failures generic", () => {
  const withoutKey = new AzureSpeechJapaneseTtsProvider({ key: " ", region: "japaneast" });
  const withoutRegion = new AzureSpeechJapaneseTtsProvider({ key: "configured", region: "" });
  const router = new TtsRouter([
    { id: "without-key", label: "Azure without key", provider: withoutKey },
    { id: "without-region", label: "Azure without region", provider: withoutRegion },
  ]);
  const [noKey, noRegion] = router.getProviderOptions();
  assert.equal(noKey.available, false);
  assert.equal(noKey.unavailableReason, "no key");
  assert.equal(noRegion.available, false);
  assert.equal(noRegion.unavailableReason, undefined);
});
