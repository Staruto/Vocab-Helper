import assert from "node:assert/strict";
import { createServer } from "node:http";
import type { AddressInfo } from "node:net";
import test from "node:test";
import { AIVISSPEECH_JA_PROVIDER_ID as aivisId, AZURE_SPEECH_JA_PROVIDER_ID as azureId, PHONON_EN_PROVIDER_ID as phononId, VOICEVOX_JA_PROVIDER_ID as voicevoxId, WINDOWS_SAPI_JA_PROVIDER_ID as sapiId,
  createTtsProviderCatalog, createTtsVoicePreview } from "../../src/tts/tts-catalog.js";
import { AZURE_KEY_ENV, DEFAULT_AZURE_VOICE, NO_ENGINE_PREFERENCES, type EnginePreferences } from "../../src/tts/tts-engine-config.js";
import { TtsCache } from "../../src/tts/tts-cache.js";
import { classifyTtsFailure, TtsFailure } from "../../src/tts/tts-requests.js";
import { TtsEngineStatusStore } from "../../src/tts/tts-status.js";
import { TtsRouter } from "../../src/tts/tts.js";
import { VoicevoxJapaneseTtsProvider } from "../../src/tts/providers/voicevox-ja-tts.js";

const voice = { ShortName: DEFAULT_AZURE_VOICE };
const wav = Buffer.from("524946462600000057415645666d74201000000001000100c05d000080bb00000200100064617461020000000000", "hex");
const speakers = [{ name: "Character", speaker_uuid: "speaker-a", styles: [{ id: 0, name: "Normal", type: "talk" }] }];

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((complete) => { resolve = complete; });
  return { promise, resolve };
}

function configuration(endpoint = "http://localhost:50021") {
  return {
    preferences: {
      ...NO_ENGINE_PREFERENCES,
      azure: { region: "japaneast" },
      voicevox: { endpoint, voice: { endpoint, styleId: 0, character: "Character", style: "Normal" } },
    } as EnginePreferences,
    hasLoadError: () => false,
  };
}

test("local checks start concurrently, leave Azure configured, and skip unsupported SAPI", async (t) => {
  t.mock.property(process, "env", { ...process.env, [AZURE_KEY_ENV]: "example-key" });
  const requests: string[] = [];
  const version = deferred<Response>();
  const sapi = deferred<void>();
  let sapiChecks = 0;
  let phononChecks = 0;
  const config = configuration();
  const store = new TtsEngineStatusStore(config, {
    platform: "win32",
    fetch: async (url) => {
      const path = new URL(String(url)).pathname;
      requests.push(path);
      return path === "/version" ? version.promise : Response.json(speakers);
    },
    checkSapi: () => { sapiChecks++; return sapi.promise; },
    checkPhonon: async () => { phononChecks++; },
  });
  const settled = deferred<void>();
  const unsubscribe = store.subscribe(() => {
    if ([voicevoxId, sapiId, phononId].every((id) => store.read(id)?.status.state === "ready")) settled.resolve();
  });
  // AivisSpeech has no voice yet, so it is not asked.
  assert.deepEqual(store.getOptions().filter(({ status }) => status.state !== "configured").map(({ id, status }) => [id, status.state]), [[aivisId, "not-configured"]]);
  store.checkLocalEngines();
  assert.deepEqual(requests, ["/version"]);
  assert.deepEqual([sapiChecks, phononChecks], [1, 1]);
  assert.equal(store.read(voicevoxId)?.status.state, "checking");
  assert.equal(store.read(sapiId)?.status.state, "checking");
  assert.equal(store.read(azureId)?.status.state, "configured");
  version.resolve(Response.json("0.24.0"));
  sapi.resolve();
  await settled.promise;
  unsubscribe();
  assert.deepEqual(requests, ["/version", "/speakers"]);

  const linux = new TtsEngineStatusStore(config, { platform: "linux", checkSapi: () => { assert.fail("Unsupported SAPI check"); } });
  assert.equal(linux.read(sapiId), undefined);
  assert.deepEqual(linux.getOptions().map(({ id }) => id), [voicevoxId, aivisId, azureId, phononId]);
  assert.match(linux.selectionNotice(sapiId)!, /Choose another engine/);
  assert.equal(linux.playbackNotice, "Audio playback requires Windows.");
  await linux.recheck(sapiId);
});

test("Azure classifies probe responses and invalidates on credential removal and rotation", async (t) => {
  t.mock.property(process, "env", { ...process.env, [AZURE_KEY_ENV]: "first-secret-key" });
  let reply = () => Response.json([voice]);
  let checks = 0;
  let now = 100;
  const store = new TtsEngineStatusStore(configuration(), {
    fetch: async (url, init) => {
      checks++;
      assert.equal(String(url), "https://japaneast.tts.speech.microsoft.com/cognitiveservices/voices/list");
      assert.equal(init?.redirect, "manual");
      assert.equal(new Headers(init?.headers).get("Ocp-Apim-Subscription-Key"), process.env[AZURE_KEY_ENV]);
      return reply();
    },
    now: () => now++,
  });
  const read = () => store.read(azureId)!.status;
  assert.equal(read().state, "configured");
  await store.recheck(azureId);
  const verified = read();
  assert.equal(verified.state, "ready");
  assert.equal(verified.checkedAt, 100);
  process.env[AZURE_KEY_ENV] = "rotated-secret-key";
  assert.equal(read().state, "configured");
  assert.equal(read().fingerprint, verified.fingerprint);
  delete process.env[AZURE_KEY_ENV];
  assert.equal(read().state, "not-configured");
  assert.match(read().detail!, /key missing/);
  await store.recheck(azureId);
  assert.equal(checks, 1);
  process.env[AZURE_KEY_ENV] = "second-secret-key";
  assert.equal(read().state, "configured");
  assert.equal(read().fingerprint, verified.fingerprint);

  for (const [status, body, state] of [
    [401, "second-secret-key", "rejected"], [403, "", "rejected"], [404, "VoiceNotFound", "rejected"],
    [400, "invalid region: second-secret-key", "rejected"], [404, "Unknown resource", "error"],
    [429, "", "error"], [500, "", "error"], [302, "", "error"],
  ] as const) {
    reply = () => new Response(body, { status, headers: { Location: "https://other.example/" } });
    await store.recheck(azureId);
    assert.equal(read().state, state, `HTTP ${status}`);
    assert.doesNotMatch(JSON.stringify(read()), /secret-key|other\.example/);
  }
  for (const [body, state] of [["{", "error"], ["[{}]", "error"], ["[]", "rejected"]] as const) {
    reply = () => new Response(body);
    await store.recheck(azureId);
    assert.equal(read().state, state);
  }
  reply = () => { throw new TypeError("second-secret-key", { cause: Object.assign(new Error(), { code: "ENOTFOUND" }) }); };
  await store.recheck(azureId);
  assert.equal(read().state, "unreachable");
  assert.equal(read().detail, "DNS lookup failed");
  assert.doesNotMatch(JSON.stringify(read()), /secret-key/);
});

test("VOICEVOX checks HTTP responses, voice identity, timeouts and refusal through a stub server", async () => {
  let mode = "ready";
  const requests: string[] = [];
  const server = createServer((request, response) => {
    requests.push(request.url!);
    if (mode === "slow") { response.writeHead(200); response.write('"'); return; }
    if (mode === "authentication") { response.writeHead(401); response.end(); return; }
    if (mode === "redirect") { response.writeHead(302, { Location: "/elsewhere" }); response.end(); return; }
    if (mode === "server-error") { response.writeHead(503); response.end(); return; }
    if (request.url === "/api/version") { response.end(mode === "malformed" ? "{" : JSON.stringify("0.24.0")); return; }
    response.end(JSON.stringify(mode === "missing" ? [] : mode === "invalid-speakers" ? [{}] : speakers));
  });
  await new Promise<void>((resolve, reject) => server.once("error", reject).listen(0, "127.0.0.1", resolve));
  const endpoint = `http://127.0.0.1:${(server.address() as AddressInfo).port}/api`;
  const config = configuration(endpoint);
  const store = new TtsEngineStatusStore(config);
  try {
    await store.recheck(voicevoxId);
    assert.equal(store.read(voicevoxId)?.status.state, "ready");
    assert.deepEqual(requests, ["/api/version", "/api/speakers"]);
    config.preferences.voicevox.voice!.speakerUuid = "other-speaker";
    await store.recheck(voicevoxId);
    assert.equal(store.read(voicevoxId)?.status.state, "rejected");
    config.preferences.voicevox.voice!.speakerUuid = "speaker-a";
    for (const [nextMode, state] of [
      ["ready", "ready"], ["missing", "rejected"], ["invalid-speakers", "error"],
      ["malformed", "error"], ["authentication", "rejected"], ["server-error", "error"], ["redirect", "error"],
    ] as const) {
      mode = nextMode;
      requests.length = 0;
      await store.recheck(voicevoxId);
      assert.equal(store.read(voicevoxId)?.status.state, state, mode);
      if (["malformed", "authentication", "server-error", "redirect"].includes(mode)) assert.deepEqual(requests, ["/api/version"]);
    }
    mode = "slow";
    const provider = new VoicevoxJapaneseTtsProvider({ endpoint, speaker: 0 });
    await assert.rejects(provider.check(new AbortController().signal, 40), (error: unknown) => {
      assert.equal(classifyTtsFailure(error).state, "unreachable");
      return true;
    });
  } finally {
    server.closeAllConnections();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }
  await store.recheck(voicevoxId);
  assert.equal(store.read(voicevoxId)?.status.state, "unreachable");
  assert.match(store.read(voicevoxId)?.status.detail ?? "", /Connection refused/);
});

test("status keeps the last result while checking and discards obsolete checks and observations", async (t) => {
  t.mock.property(process, "env", { ...process.env, [AZURE_KEY_ENV]: "example-key" });
  const config = configuration();
  const requests: Array<{ signal: AbortSignal; result: ReturnType<typeof deferred<Response>> }> = [];
  const store = new TtsEngineStatusStore(config, { fetch: (_url, init) => {
    const result = deferred<Response>();
    requests.push({ signal: init!.signal!, result });
    return result.promise;
  } });
  const first = store.recheck(azureId);
  assert.equal(store.read(azureId)?.status.state, "checking");
  const second = store.recheck(azureId);
  assert.equal(requests[0]!.signal.aborted, true);
  requests[1]!.result.resolve(Response.json([voice]));
  await second;
  requests[0]!.result.resolve(new Response(null, { status: 500 }));
  await first;
  assert.equal(store.read(azureId)?.status.state, "ready");

  const third = store.recheck(azureId);
  assert.equal(store.read(azureId)?.rechecking, true);
  assert.equal(store.read(azureId)?.status.state, "ready");
  store.observeSynthesis(azureId)?.({ ok: false, error: new TtsFailure("http", "Azure Speech returned HTTP 403.", 403) });
  requests[2]!.result.resolve(Response.json([voice]));
  await third;
  assert.equal(store.read(azureId)?.status.state, "rejected");
  assert.equal(store.read(azureId)?.rechecking, false);

  const fourth = store.recheck(azureId);
  const oldPlayback = store.observeSynthesis(azureId);
  config.preferences.azure.region = "eastus";
  requests[3]!.result.resolve(Response.json([voice]));
  await fourth;
  assert.equal(store.read(azureId)?.status.state, "configured");
  config.preferences.azure.region = "japaneast";
  oldPlayback?.({ ok: true });
  assert.equal(store.read(azureId)?.status.state, "configured");
});

test("fresh playback alone updates status and permits recovery; output errors and cache hits leave status alone", async (t) => {
  t.mock.property(process, "env", { ...process.env, [AZURE_KEY_ENV]: "example-key" });
  const config = configuration();
  let mode = "online";
  let syntheses = 0;
  t.mock.method(globalThis, "fetch", async (url: string) => {
    assert.match(url, /cognitiveservices\/v1$/);
    syntheses++;
    if (mode === "offline") throw new TypeError("fetch failed", { cause: Object.assign(new Error(), { code: "ECONNREFUSED" }) });
    if (mode === "refused") return new Response(null, { status: 403 });
    return new Response(wav);
  });
  let cached = false;
  let outputError = false;
  let now = 0;
  const store = new TtsEngineStatusStore(config, { platform: "win32", now: () => ++now });
  const cache = new TtsCache();
  t.mock.method(cache, "get", async () => cached ? { data: wav, format: "wav" } : null);
  t.mock.method(cache, "set", async () => true);
  const audioPlayer = { async play() { if (outputError) throw new Error("Device busy"); }, stop() {} };
  const router = new TtsRouter(createTtsProviderCatalog(config.preferences), azureId, {
    cache, audioPlayer, getEngineStatus: (id) => store.read(id)?.status, observeSynthesis: (id) => store.observeSynthesis(id),
  });
  const notices: string[] = [];
  const speak = () => router.speak({ text: "猫", languageCode: "JP", onStatus: (message) => notices.push(message) });
  const read = () => store.read(azureId)!.status;
  cached = true;
  await speak();
  assert.equal(read().state, "configured");
  assert.equal(syntheses, 0);
  cached = false;
  await speak();
  assert.equal(read().state, "ready");
  mode = "offline";
  await assert.rejects(speak(), /Connection refused/);
  assert.equal(read().state, "unreachable");
  mode = "refused";
  await assert.rejects(speak(), /HTTP 403/);
  assert.equal(read().state, "rejected");
  mode = "online";
  outputError = true;
  await assert.rejects(speak(), /Device busy/);
  assert.equal(read().state, "ready");
  assert.equal(read().checkedAt, 4);
  cached = true;
  await assert.rejects(speak(), /Device busy/);
  assert.equal(read().checkedAt, 4);
  assert.equal(syntheses, 4);
  assert.ok(notices.some((message) => message.includes("Unchecked")));
  assert.ok(notices.some((message) => message.includes("rejected")));
});

test("preview observations require matching saved configuration and a current playback session", async (t) => {
  t.mock.property(process, "env", { ...process.env, [AZURE_KEY_ENV]: "example-key" });
  const config = configuration();
  const store = new TtsEngineStatusStore(config);
  const pending = deferred<Response>();
  let syntheses = 0;
  t.mock.method(globalThis, "fetch", async () => ++syntheses === 3 ? pending.promise : new Response(wav));
  const player = { async play() {}, stop() {} };
  await createTtsVoicePreview("azure", { ...config.preferences, azure: { region: "eastus" } }, player, store).play();
  assert.equal(store.read(azureId)?.status.state, "configured");
  const matching = createTtsVoicePreview("azure", config.preferences, player, store);
  await matching.play();
  const verified = store.read(azureId)?.status;
  assert.equal(verified?.state, "ready");
  const playing = matching.play();
  matching.stop();
  pending.resolve(new Response(null, { status: 403 }));
  await playing;
  assert.deepEqual(store.read(azureId)?.status, verified);
});
