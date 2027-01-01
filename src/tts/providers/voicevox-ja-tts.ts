import type { TtsProvider, TtsRequest, TtsSessionToken } from "../tts.js";
import type { TtsAudio, TtsCacheDescriptor, TtsSynthesisProvider } from "../tts-audio.js";
import { DEFAULT_VOICEVOX_SPEED, isEngineLabel, isVoicevoxStyleId, normalizeVoicevoxEndpoint, voicevoxEngines, type VoicevoxEngine } from "../tts-engine-config.js";
import { TtsFailure, ttsJson, ttsRequest, ttsWave } from "../tts-requests.js";
import { askWithReadings, type VoicevoxQuery } from "./voicevox-readings.js";

export type VoicevoxJapaneseTtsOptions = {
  engine?: VoicevoxEngine;
  endpoint?: string;
  speaker?: string | number;
  speakerUuid?: string;
  speedScale?: number;
  timeoutMs?: number;
  fetch?: typeof globalThis.fetch;
};

/** Speaks with VOICEVOX, or with an engine that answers like it. */
export class VoicevoxJapaneseTtsProvider implements TtsProvider, TtsSynthesisProvider {
  private readonly engine: VoicevoxEngine;
  private readonly name: string;
  private readonly endpoint: string;
  private readonly speaker: string;
  private readonly speakerUuid?: string;
  private readonly speedScale: number;
  private readonly timeoutMs: number;
  private readonly fetcher: typeof globalThis.fetch;

  constructor(options: VoicevoxJapaneseTtsOptions = {}) {
    this.engine = options.engine ?? "voicevox";
    const { name, defaultEndpoint } = voicevoxEngines[this.engine];
    this.name = name;
    this.endpoint = (options.endpoint ?? defaultEndpoint).trim().replace(/\/+$/, "");
    this.speaker = String(options.speaker ?? "").trim();
    this.speakerUuid = options.speakerUuid;
    this.speedScale = options.speedScale ?? DEFAULT_VOICEVOX_SPEED;
    this.timeoutMs = options.timeoutMs ?? 30_000;
    this.fetcher = options.fetch ?? globalThis.fetch;
  }

  supports(languageCode: string): boolean { return /^(jp|ja|ja-jp)$/i.test(languageCode.trim()); }
  isAvailable(): boolean { return !this.getConfigurationError() && Boolean(this.fetcher); }
  getConfigurationError(): string | undefined {
    const issues = [];
    try { normalizeVoicevoxEndpoint(this.endpoint); } catch { issues.push(`Set a valid ${this.name} endpoint.`); }
    if (!this.speaker || !/^(0|[1-9]\d*)$/.test(this.speaker) || !isVoicevoxStyleId(Number(this.speaker))) issues.push("Choose a voice first.");
    return issues.join(" ") || undefined;
  }
  cacheDescriptor(request?: TtsRequest): TtsCacheDescriptor {
    const model: unknown[] = [this.engine, this.endpoint, this.speedScale];
    if (this.speakerUuid) model.push(this.speakerUuid);
    // Another reading of a word makes another sound.
    if (request?.words?.length) model.push(request.words);
    return { voice: this.speaker, model: JSON.stringify(model), format: "wav" };
  }

  async check(signal: AbortSignal, timeoutMs = 2_000): Promise<void> {
    const versionError = `${this.name} returned an invalid version.`;
    const version = await ttsRequest(this.fetcher, `${this.endpoint}/version`, {}, signal, timeoutMs, `${this.name} version lookup`,
      (response) => ttsJson(response, versionError));
    if (typeof version !== "string" || !version.trim()) throw new TtsFailure("response", versionError);
    const characters = await fetchVoicevoxCharacters(this.endpoint, signal, this.fetcher, timeoutMs, true, this.name);
    if (!characters.some(({ speakerUuid, styles }) => (!this.speakerUuid || this.speakerUuid === speakerUuid)
      && styles.some(({ id }) => String(id) === this.speaker))) {
      throw new TtsFailure("voice", `The selected voice was not found in ${this.name}.`);
    }
  }

  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    if (!this.supports(request.languageCode)) throw new Error(`${this.name} does not support language ${request.languageCode}.`);
    const configurationError = this.getConfigurationError();
    if (configurationError) throw new TtsFailure("config", configurationError);
    if (!this.fetcher) throw new Error(`${this.name} is unavailable because fetch is not supported.`);
    const query = await askWithReadings(request.text, request.words ?? [], (text) => this.audioQuery(text, token));
    const data = await ttsRequest(this.fetcher, `${this.endpoint}/synthesis?speaker=${encodeURIComponent(this.speaker)}`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ ...query, speedScale: this.speedScale }),
    }, token.signal, this.timeoutMs, `${this.name} synthesis`, (response) => ttsWave(response, `${this.name} returned invalid WAV audio.`),
    { classifyRefusal: true, followRedirects: true });
    return { data, format: "wav", mimeType: "audio/wav" };
  }

  private async audioQuery(text: string, token: TtsSessionToken): Promise<VoicevoxQuery> {
    const error = `${this.name} returned an invalid audio query.`;
    const query = await ttsRequest(this.fetcher, `${this.endpoint}/audio_query?${new URLSearchParams({ text, speaker: this.speaker })}`, { method: "POST" }, token.signal,
      this.timeoutMs, `${this.name} audio query`, (response) => ttsJson(response, error), { classifyRefusal: true, followRedirects: true });
    if (!query || typeof query !== "object" || Array.isArray(query)) throw new TtsFailure("response", error);
    return query;
  }

  async speak(request: TtsRequest, token?: TtsSessionToken): Promise<void> {
    if (!token) throw new Error("The engine requires the shared TTS session.");
    await this.synthesize(request, token);
  }

  stop(): void { /* cancellation is owned by TtsSessionToken */ }
}

export type VoicevoxCharacter = { name: string; speakerUuid?: string; styles: { id: number; name: string }[] };

export async function listVoicevoxCharacters(endpoint: string, signal: AbortSignal, fetcher = globalThis.fetch, engine: VoicevoxEngine = "voicevox"): Promise<VoicevoxCharacter[]> {
  const { name } = voicevoxEngines[engine];
  const address = normalizeVoicevoxEndpoint(endpoint);
  let characters: VoicevoxCharacter[];
  try {
    characters = await fetchVoicevoxCharacters(address, signal, fetcher, 5_000, false, name);
  } catch {
    if (signal.aborted) throw signal.reason;
    throw new Error(`Could not load voices. Check the endpoint and that ${name} is running.`);
  }
  if (!characters.length) throw new Error(`${name} returned no speech voices.`);
  return characters;
}

async function fetchVoicevoxCharacters(endpoint: string, signal: AbortSignal, fetcher: typeof fetch, timeoutMs: number, strict: boolean, name: string): Promise<VoicevoxCharacter[]> {
  const invalid = () => new TtsFailure("response", `${name} returned an invalid speaker list.`);
  const data = await ttsRequest(fetcher, `${endpoint}/speakers`, {}, signal, timeoutMs, `${name} speaker lookup`,
    (response) => ttsJson(response, invalid().message), { classifyRefusal: true, followRedirects: !strict });
  if (!Array.isArray(data)) throw invalid();
  const characters: VoicevoxCharacter[] = [];
  for (const character of data) {
    if (!isEngineLabel(character?.name) || !Array.isArray(character.styles)
      || (character.speaker_uuid !== undefined && !isEngineLabel(character.speaker_uuid))) {
      if (strict) throw invalid();
      continue;
    }
    const styles: VoicevoxCharacter["styles"] = [];
    for (const style of character.styles) {
      if (!isVoicevoxStyleId(style?.id) || !isEngineLabel(style?.name) || (style.type !== undefined && typeof style.type !== "string")) {
        if (strict) throw invalid();
        continue;
      }
      if (style.type === undefined || style.type === "talk" || style.type === "streaming_talk") styles.push({ id: style.id, name: style.name.trim() });
    }
    if (!styles.length) continue;
    const entry: VoicevoxCharacter = { name: character.name.trim(), styles };
    if (isEngineLabel(character.speaker_uuid)) entry.speakerUuid = character.speaker_uuid.trim();
    characters.push(entry);
  }
  return characters;
}
