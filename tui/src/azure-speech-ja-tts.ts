import type { TtsProvider, TtsRequest, TtsSessionToken } from "./tts.js";
import type { TtsAudio, TtsCacheDescriptor, TtsSynthesisProvider } from "./tts-audio.js";
import { AZURE_KEY_ENV, DEFAULT_AZURE_VOICE, normalizeAzureRegion } from "./tts-engine-config.js";

export type AzureSpeechJapaneseTtsOptions = {
  key?: string;
  region?: string;
  voice?: string;
  timeoutMs?: number;
  fetch?: typeof globalThis.fetch;
};

export const DEFAULT_AZURE_SPEECH_JA_VOICE = DEFAULT_AZURE_VOICE;

export class AzureSpeechJapaneseTtsProvider implements TtsProvider, TtsSynthesisProvider {
  private readonly key: string;
  private readonly region: string;
  private readonly voice: string;
  private readonly timeoutMs: number;
  private readonly fetcher: typeof globalThis.fetch;

  constructor(options: AzureSpeechJapaneseTtsOptions = {}) {
    this.key = (options.key ?? process.env[AZURE_KEY_ENV] ?? "").trim();
    const region = options.region ?? process.env.VOCAB_HELPER_AZURE_SPEECH_REGION ?? "";
    try { this.region = normalizeAzureRegion(region); } catch { this.region = ""; }
    this.voice = (options.voice ?? process.env.VOCAB_HELPER_AZURE_SPEECH_VOICE ?? DEFAULT_AZURE_SPEECH_JA_VOICE).trim() || DEFAULT_AZURE_SPEECH_JA_VOICE;
    this.timeoutMs = options.timeoutMs ?? 30_000;
    this.fetcher = options.fetch ?? globalThis.fetch;
  }

  supports(languageCode: string): boolean { return /^(jp|ja|ja-jp)$/i.test(languageCode.trim()); }
  isAvailable(): boolean { return Boolean(this.key && this.region && this.voice && this.fetcher); }
  getUnavailableReason(): "no key" | undefined { return this.key ? undefined : "no key"; }
  cacheDescriptor(): TtsCacheDescriptor { return { voice: this.voice, model: "azure-speech", format: "wav" }; }

  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    if (!this.supports(request.languageCode)) throw new Error(`Azure Japanese TTS does not support language ${request.languageCode}.`);
    if (!this.key || !this.region) throw new Error("Azure Speech credentials are not configured (VOCAB_HELPER_AZURE_SPEECH_KEY and VOCAB_HELPER_AZURE_SPEECH_REGION).");
    const escaped = escapeXml(request.text);
    const ssml = `<speak version="1.0" xmlns="http://www.w3.org/2001/10/synthesis" xml:lang="ja-JP"><voice name="${escapeXml(this.voice)}">${escaped}</voice></speak>`;
    const controller = new AbortController();
    const onAbort = (): void => controller.abort(token.signal.reason);
    token.signal.addEventListener("abort", onAbort, { once: true });
    const timeout = setTimeout(() => controller.abort(new Error("timeout")), this.timeoutMs);
    try {
      if (!token.isCurrent()) throw new Error("Azure Speech synthesis was cancelled.");
      let response: Response;
      try {
        response = await this.fetcher(`https://${this.region}.tts.speech.microsoft.com/cognitiveservices/v1`, {
          method: "POST", redirect: "error",
          headers: { "Content-Type": "application/ssml+xml", "X-Microsoft-OutputFormat": "riff-24khz-16bit-mono-pcm", "User-Agent": "VocabHelper" , "Ocp-Apim-Subscription-Key": this.key },
          body: ssml, signal: controller.signal,
        });
      } catch (error) {
        if (token.signal.aborted) throw new Error("Azure Speech synthesis was cancelled.");
        if (controller.signal.aborted) throw new Error(`Azure Speech request timed out after ${this.timeoutMs} ms.`);
        throw new Error(`Azure Speech request failed: ${redact(error, this.key)}`);
      }
      if (!response.ok) throw new Error(`Azure Speech synthesis failed with HTTP ${response.status}.`);
      if (!token.isCurrent()) throw new Error("Azure Speech synthesis was cancelled.");
      const data = new Uint8Array(await response.arrayBuffer());
      if (!token.isCurrent()) throw new Error("Azure Speech synthesis was cancelled.");
      return { data, format: "wav", mimeType: "audio/wav" };
    } finally { clearTimeout(timeout); token.signal.removeEventListener("abort", onAbort); }
  }

  async speak(request: TtsRequest, token?: TtsSessionToken): Promise<void> {
    if (!token) throw new Error("Azure Speech requires the shared TTS session.");
    await this.synthesize(request, token);
  }

  stop(): void { /* cancellation is owned by TtsSessionToken */ }
}

function escapeXml(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
}

function redact(error: unknown, secret: string): string {
  const message = error instanceof Error ? error.message : String(error);
  return secret ? message.split(secret).join("[redacted]") : message;
}
