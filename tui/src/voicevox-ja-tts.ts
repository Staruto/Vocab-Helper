import type { TtsProvider, TtsRequest, TtsSessionToken } from "./tts.js";
import type { TtsAudio, TtsCacheDescriptor, TtsSynthesisProvider } from "./tts-audio.js";
import { DEFAULT_VOICEVOX_ENDPOINT, DEFAULT_VOICEVOX_SPEED, isEngineLabel, isVoicevoxStyleId, normalizeVoicevoxEndpoint } from "./tts-engine-config.js";

export type VoicevoxJapaneseTtsOptions = {
  endpoint?: string;
  speaker?: string | number;
  speedScale?: number;
  timeoutMs?: number;
  fetch?: typeof globalThis.fetch;
};

export class VoicevoxJapaneseTtsProvider implements TtsProvider, TtsSynthesisProvider {
  private readonly endpoint: string;
  private readonly speaker: string;
  private readonly speedScale: number;
  private readonly timeoutMs: number;
  private readonly fetcher: typeof globalThis.fetch;

  constructor(options: VoicevoxJapaneseTtsOptions = {}) {
    this.endpoint = (options.endpoint ?? DEFAULT_VOICEVOX_ENDPOINT).trim().replace(/\/+$/, "");
    this.speaker = String(options.speaker ?? "").trim();
    this.speedScale = options.speedScale ?? DEFAULT_VOICEVOX_SPEED;
    this.timeoutMs = options.timeoutMs ?? 30_000;
    this.fetcher = options.fetch ?? globalThis.fetch;
  }

  supports(languageCode: string): boolean { return /^(jp|ja|ja-jp)$/i.test(languageCode.trim()); }
  isAvailable(): boolean { return !this.getConfigurationError() && Boolean(this.fetcher); }
  getConfigurationError(): string | undefined {
    if (!this.speaker) return "Choose a voice first.";
    if (!this.endpoint) return "Set a VOICEVOX endpoint first.";
  }
  cacheDescriptor(): TtsCacheDescriptor {
    return { voice: this.speaker, model: JSON.stringify(["voicevox", this.endpoint, this.speedScale]), format: "wav" };
  }

  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    if (!this.supports(request.languageCode)) throw new Error(`VOICEVOX Japanese TTS does not support language ${request.languageCode}.`);
    const configurationError = this.getConfigurationError();
    if (configurationError) throw new Error(configurationError);
    if (!this.fetcher) throw new Error("VOICEVOX engine is unavailable because fetch is not supported.");
    const query = new URLSearchParams({ text: request.text, speaker: this.speaker });
    const queryBody = await this.request(`${this.endpoint}/audio_query?${query}`, { method: "POST" }, token, "audio_query",
      async (response): Promise<unknown> => {
        try { return await response.json(); } catch { throw new Error("VOICEVOX returned an invalid audio query."); }
      });
    if (!queryBody || typeof queryBody !== "object" || Array.isArray(queryBody)) throw new Error("VOICEVOX returned an invalid audio query.");
    if (!token.isCurrent()) throw new Error("VOICEVOX synthesis was cancelled.");
    const data = await this.request(`${this.endpoint}/synthesis?speaker=${encodeURIComponent(this.speaker)}`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ ...queryBody, speedScale: this.speedScale }),
    }, token, "synthesis", (response) => response.arrayBuffer());
    return { data: new Uint8Array(data), format: "wav", mimeType: "audio/wav" };
  }

  async speak(request: TtsRequest, token?: TtsSessionToken): Promise<void> {
    if (!token) throw new Error("VOICEVOX requires the shared TTS session.");
    await this.synthesize(request, token);
  }

  stop(): void { /* cancellation is owned by TtsSessionToken */ }

  private async request<Body>(url: string, init: RequestInit, token: TtsSessionToken, stage: string, readBody: (response: Response) => Promise<Body>): Promise<Body> {
    if (!token.isCurrent()) throw new Error("VOICEVOX synthesis was cancelled.");
    const controller = new AbortController();
    const onAbort = (): void => controller.abort(token.signal.reason);
    token.signal.addEventListener("abort", onAbort, { once: true });
    const timeout = setTimeout(() => controller.abort(new Error("timeout")), this.timeoutMs);
    try {
      const response = await this.fetcher(url, { ...init, signal: controller.signal });
      if (!response.ok) throw new Error(`HTTP ${response.status}`);
      const body = await readBody(response);
      if (!token.isCurrent()) throw new Error("VOICEVOX synthesis was cancelled.");
      return body;
    } catch (error) {
      if (token.signal.aborted) throw new Error("VOICEVOX synthesis was cancelled.");
      if (controller.signal.aborted) throw new Error(`VOICEVOX ${stage} request timed out after ${this.timeoutMs} ms.`);
      throw new Error(`VOICEVOX ${stage} request failed: ${error instanceof Error ? error.message : String(error)}`);
    } finally { clearTimeout(timeout); token.signal.removeEventListener("abort", onAbort); }
  }
}

export type VoicevoxCharacter = { name: string; styles: { id: number; name: string }[] };

export async function listVoicevoxCharacters(endpoint: string, signal: AbortSignal, fetcher = globalThis.fetch): Promise<VoicevoxCharacter[]> {
  const address = normalizeVoicevoxEndpoint(endpoint);
  const requestSignal = AbortSignal.any([signal, AbortSignal.timeout(5000)]);
  let data: unknown;
  try {
    const response = await fetcher(`${address}/speakers`, { signal: requestSignal });
    if (!response.ok) throw new Error();
    data = await response.json();
  } catch {
    if (signal.aborted) throw signal.reason;
    throw new Error("Could not load voices. Check the endpoint and that VOICEVOX is running.");
  }
  const characters: VoicevoxCharacter[] = [];
  if (Array.isArray(data)) {
    for (const character of data) {
      if (!isEngineLabel(character?.name) || !Array.isArray(character.styles)) continue;
      const styles: VoicevoxCharacter["styles"] = [];
      for (const style of character.styles) {
        if (isVoicevoxStyleId(style?.id) && isEngineLabel(style?.name)
          && (style.type === undefined || style.type === "talk" || style.type === "streaming_talk")) {
          styles.push({ id: style.id, name: style.name.trim() });
        }
      }
      if (styles.length) characters.push({ name: character.name.trim(), styles });
    }
  }
  if (!characters.length) throw new Error("VOICEVOX returned no speech voices.");
  return characters;
}
