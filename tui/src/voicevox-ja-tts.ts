import type { TtsProvider, TtsRequest, TtsSessionToken } from "./tts.js";
import type { TtsAudio, TtsCacheDescriptor, TtsSynthesisProvider } from "./tts-audio.js";

export type VoicevoxJapaneseTtsOptions = {
  endpoint?: string;
  speaker?: string | number;
  timeoutMs?: number;
  fetch?: typeof globalThis.fetch;
};

export class VoicevoxJapaneseTtsProvider implements TtsProvider, TtsSynthesisProvider {
  private readonly endpoint: string;
  private readonly speaker: string;
  private readonly timeoutMs: number;
  private readonly fetcher: typeof globalThis.fetch;

  constructor(options: VoicevoxJapaneseTtsOptions = {}) {
    this.endpoint = (options.endpoint ?? process.env.VOCAB_HELPER_VOICEVOX_ENDPOINT ?? "").trim().replace(/\/+$/, "");
    this.speaker = String(options.speaker ?? process.env.VOCAB_HELPER_VOICEVOX_SPEAKER ?? "").trim();
    this.timeoutMs = options.timeoutMs ?? 30_000;
    this.fetcher = options.fetch ?? globalThis.fetch;
  }

  supports(languageCode: string): boolean { return /^(jp|ja|ja-jp)$/i.test(languageCode.trim()); }
  isAvailable(): boolean { return Boolean(this.endpoint && this.speaker && this.fetcher); }
  cacheDescriptor(): TtsCacheDescriptor { return { voice: this.speaker, model: "voicevox", format: "wav" }; }

  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    if (!this.supports(request.languageCode)) throw new Error(`VOICEVOX Japanese TTS does not support language ${request.languageCode}.`);
    if (!this.endpoint) throw new Error("VOICEVOX engine endpoint is not configured (VOCAB_HELPER_VOICEVOX_ENDPOINT).");
    if (!this.speaker) throw new Error("VOICEVOX speaker is not configured (VOCAB_HELPER_VOICEVOX_SPEAKER).");
    if (!this.fetcher) throw new Error("VOICEVOX engine is unavailable because fetch is not supported.");
    const query = new URLSearchParams({ text: request.text, speaker: this.speaker });
    const queryResponse = await this.request(`${this.endpoint}/audio_query?${query}`, { method: "POST" }, token, "audio_query");
    const queryBody = await queryResponse.text();
    if (!token.isCurrent()) throw new Error("VOICEVOX synthesis was cancelled.");
    const synthesisResponse = await this.request(`${this.endpoint}/synthesis?speaker=${encodeURIComponent(this.speaker)}`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: queryBody,
    }, token, "synthesis");
    return { data: new Uint8Array(await synthesisResponse.arrayBuffer()), format: "wav", mimeType: "audio/wav" };
  }

  async speak(request: TtsRequest, token?: TtsSessionToken): Promise<void> {
    if (!token) throw new Error("VOICEVOX requires the shared TTS session.");
    await this.synthesize(request, token);
  }

  stop(): void { /* cancellation is owned by TtsSessionToken */ }

  private async request(url: string, init: RequestInit, token: TtsSessionToken, stage: string): Promise<Response> {
    if (!token.isCurrent()) throw new Error("VOICEVOX synthesis was cancelled.");
    const controller = new AbortController();
    const onAbort = (): void => controller.abort(token.signal.reason);
    token.signal.addEventListener("abort", onAbort, { once: true });
    const timeout = setTimeout(() => controller.abort(new Error("timeout")), this.timeoutMs);
    try {
      let response: Response;
      try { response = await this.fetcher(url, { ...init, signal: controller.signal }); }
      catch (error) {
        if (token.signal.aborted) throw new Error("VOICEVOX synthesis was cancelled.");
        if (controller.signal.aborted) throw new Error(`VOICEVOX ${stage} request timed out after ${this.timeoutMs} ms.`);
        throw new Error(`VOICEVOX ${stage} request failed: ${error instanceof Error ? error.message : String(error)}`);
      }
      if (!response.ok) throw new Error(`VOICEVOX ${stage} failed with HTTP ${response.status} ${response.statusText}.`);
      if (!token.isCurrent()) throw new Error("VOICEVOX synthesis was cancelled.");
      return response;
    } finally { clearTimeout(timeout); token.signal.removeEventListener("abort", onAbort); }
  }
}
