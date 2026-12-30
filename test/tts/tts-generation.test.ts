import assert from "node:assert/strict";
import { mkdtemp, readdir, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { TtsCache } from "../../src/tts/tts-cache.js";
import { TtsRouter, type TtsProvider, type TtsRequest, type TtsSessionToken } from "../../src/tts/tts.js";
import type { TtsAudio } from "../../src/tts/tts-audio.js";
import type { AudioPlayer } from "../../src/tts/audio-player.js";

class FakeSynthesizer implements TtsProvider {
  requests: TtsRequest[] = [];
  stops = 0;
  pending: Array<() => void> = [];
  supports(code: string): boolean { return code === "JP"; }
  isAvailable(): boolean { return true; }
  async speak(): Promise<void> {}
  stop(): void { this.stops += 1; }
  cacheDescriptor(): { voice: string; model: string; format: string } { return { voice: "fake", model: "fake", format: "wav" }; }
  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    this.requests.push(request);
    await new Promise<void>((resolve) => this.pending.push(resolve));
    if (!token.isCurrent()) throw new Error("stale");
    return { data: new Uint8Array([request.text.length]), format: "wav" };
  }
}

class FakePlayer implements AudioPlayer {
  plays: TtsAudio[] = [];
  stops = 0;
  async play(audio: TtsAudio, token: TtsSessionToken): Promise<void> { if (token.isCurrent()) this.plays.push(audio); }
  stop(): void { this.stops += 1; }
}

async function release(directory: string): Promise<void> { await rm(directory, { recursive: true, force: true }); }
/** Waits until the router asks for audio. The cache reads a file first, which can take a moment. */
async function waitForRequest(provider: FakeSynthesizer): Promise<void> {
  const deadline = Date.now() + 5_000;
  while (provider.pending.length === 0) {
    if (Date.now() > deadline) assert.fail("The router never asked for audio");
    await delay(1);
  }
}
async function resolvePending(provider: FakeSynthesizer): Promise<void> {
  await waitForRequest(provider);
  provider.pending.shift()!();
}

test("generation replacement prevents stale synthesis from writing or playing", async () => {
  const directory = await mkdtemp(join(tmpdir(), "vocabhelper-tts-"));
  try {
    const cache = new TtsCache({ directory });
    const provider = new FakeSynthesizer();
    const player = new FakePlayer();
    const router = new TtsRouter([{ id: "fake", label: "Fake", provider }], "fake", { cache, audioPlayer: player });
    const first = router.speak({ languageCode: "JP", text: "first" });
    await waitForRequest(provider);
    const second = router.speak({ languageCode: "JP", text: "second" });
    await resolvePending(provider);
    await resolvePending(provider);
    await Promise.all([first, second]);
    assert.equal(provider.requests.length, 2);
    assert.equal(player.plays.length, 1);
    assert.deepEqual(Array.from(player.plays[0]!.data), [6]);
    assert.equal((await readdir(directory)).filter((name) => name.endsWith(".tts")).length, 1);
  } finally { await release(directory); }
});

test("a completed synthesis is served from cache on the next request", async () => {
  const directory = await mkdtemp(join(tmpdir(), "vocabhelper-tts-"));
  try {
    const cache = new TtsCache({ directory });
    const provider = new FakeSynthesizer();
    const player = new FakePlayer();
    const router = new TtsRouter([{ id: "fake", label: "Fake", provider }], "fake", { cache, audioPlayer: player });
    const first = router.speak({ languageCode: "JP", text: "same" });
    await resolvePending(provider);
    await first;
    await router.speak({ languageCode: "JP", text: "same" });
    assert.equal(provider.requests.length, 1);
    assert.equal(player.plays.length, 2);
  } finally { await release(directory); }
});

test("stop aborts the current generation and removes temporary cache output", async () => {
  const directory = await mkdtemp(join(tmpdir(), "vocabhelper-tts-"));
  try {
    const cache = new TtsCache({ directory });
    const provider = new FakeSynthesizer();
    const player = new FakePlayer();
    const router = new TtsRouter([{ id: "fake", label: "Fake", provider }], "fake", { cache, audioPlayer: player });
    const speaking = router.speak({ languageCode: "JP", text: "cancel" });
    await waitForRequest(provider);
    router.stop();
    await resolvePending(provider);
    await speaking;
    assert.equal(provider.stops, 1);
    assert.equal(player.plays.length, 0);
    assert.deepEqual(await readdir(directory), []);
  } finally { await release(directory); }
});
