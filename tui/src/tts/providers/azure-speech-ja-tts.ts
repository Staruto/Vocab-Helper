import type { TtsProvider, TtsRequest, TtsSessionToken } from "../tts.js";
import type { TtsAudio, TtsCacheDescriptor, TtsSynthesisProvider } from "../tts-audio.js";
import { AZURE_KEY_ENV, DEFAULT_AZURE_VOICE, isEngineLabel, normalizeAzureRegion } from "../tts-engine-config.js";
import { TtsFailure, ttsJson, ttsRequest, ttsWave } from "../tts-requests.js";

export type AzureSpeechJapaneseTtsOptions = {
  key?: string;
  region?: string;
  voice?: string;
  timeoutMs?: number;
  fetch?: typeof globalThis.fetch;
};

export const DEFAULT_AZURE_SPEECH_JA_VOICE = DEFAULT_AZURE_VOICE;

export class AzureSpeechJapaneseTtsProvider implements TtsProvider, TtsSynthesisProvider {
  private readonly configuredKey?: string;
  private readonly region: string;
  private readonly voice: string;
  private readonly timeoutMs: number;
  private readonly fetcher: typeof globalThis.fetch;

  constructor(options: AzureSpeechJapaneseTtsOptions = {}) {
    this.configuredKey = options.key;
    const region = options.region ?? "";
    try { this.region = normalizeAzureRegion(region); } catch { this.region = ""; }
    this.voice = options.voice?.trim() ?? DEFAULT_AZURE_SPEECH_JA_VOICE;
    this.timeoutMs = options.timeoutMs ?? 30_000;
    this.fetcher = options.fetch ?? globalThis.fetch;
  }

  supports(languageCode: string): boolean { return /^(jp|ja|ja-jp)$/i.test(languageCode.trim()); }
  private get key(): string { return (this.configuredKey ?? process.env[AZURE_KEY_ENV] ?? "").trim(); }
  isAvailable(): boolean { return !this.getConfigurationError() && Boolean(this.fetcher); }
  getConfigurationError(): string | undefined {
    const issues = [];
    if (!this.region) issues.push("Set an Azure region first.");
    if (!this.key) issues.push("Azure Speech key missing.");
    else if (!/^[\x21-\x7e]+$/.test(this.key)) issues.push("Azure Speech key is invalid.");
    if (!isEngineLabel(this.voice)) issues.push("Set a valid Azure voice.");
    return issues.join(" ") || undefined;
  }
  cacheDescriptor(): TtsCacheDescriptor { return { voice: this.voice, model: "azure-speech", format: "wav" }; }

  private get speechUrl(): string { return `https://${this.region}.tts.speech.microsoft.com/cognitiveservices`; }

  async check(signal: AbortSignal, timeoutMs = 5_000): Promise<void> {
    const invalid = "Azure Speech returned an invalid voice list.";
    const voices = await ttsRequest(this.fetcher, `${this.speechUrl}/voices/list`, {
      headers: { "Ocp-Apim-Subscription-Key": this.key },
    }, signal, timeoutMs, "Azure Speech voice lookup", (response) => ttsJson(response, invalid), { classifyRefusal: true });
    if (!Array.isArray(voices) || voices.some((voice) => !isEngineLabel(voice?.ShortName))) throw new TtsFailure("response", invalid);
    if (!voices.some((voice) => voice.ShortName === this.voice)) throw new TtsFailure("voice", "The selected voice was not found in this Azure region.");
  }

  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    if (!this.supports(request.languageCode)) throw new Error(`Azure Japanese TTS does not support language ${request.languageCode}.`);
    const configurationError = this.getConfigurationError();
    if (configurationError) throw new TtsFailure("config", configurationError);
    const escaped = escapeXml(request.text);
    const ssml = `<speak version="1.0" xmlns="http://www.w3.org/2001/10/synthesis" xml:lang="ja-JP"><voice name="${escapeXml(this.voice)}">${escaped}</voice></speak>`;
    const data = await ttsRequest(this.fetcher, `${this.speechUrl}/v1`, {
      method: "POST",
      headers: { "Content-Type": "application/ssml+xml", "X-Microsoft-OutputFormat": "riff-24khz-16bit-mono-pcm", "User-Agent": "VocabHelper", "Ocp-Apim-Subscription-Key": this.key },
      body: ssml,
    }, token.signal, this.timeoutMs, "Azure Speech synthesis", (response) => ttsWave(response, "Azure Speech returned invalid WAV audio."), { classifyRefusal: true });
    return { data, format: "wav", mimeType: "audio/wav" };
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
