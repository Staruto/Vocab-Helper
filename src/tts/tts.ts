import type { AudioPlayer } from "./audio-player.js";
import { WindowsWavAudioPlayer } from "./audio-player.js";
import { TtsCache, type TtsCacheKey, descriptorForCache, normalizeTtsLanguage } from "./tts-cache.js";
import { isTtsSynthesisProvider, type TtsAudio, type TtsSynthesisProvider } from "./tts-audio.js";
import type { TtsStatus } from "./tts-status.js";

/** A word in a text, and the ways in which it can be read there. */
export type SpokenWord = { start: number; end: number; readings: string[] };

export type TtsRequest = {
  languageCode: string;
  text: string;
  /** The words whose reading is known, for engines that can be told how to read. */
  words?: SpokenWord[];
  onStatus?: (message: string) => void;
};

/** The seam implemented by every concrete text-to-speech engine. */
export interface TtsProvider {
  supports(languageCode: string): boolean;
  speak(request: TtsRequest, token?: TtsSessionToken): Promise<void>;
  stop(): void;
  /** Whether the host can run this provider. Providers may omit this when always available. */
  isAvailable?(): boolean;
  getConfigurationError?(): string | undefined;
  /** What the settings of the engine for a language still need. */
  configurationErrorForLanguage?(languageCode: string): string | undefined;
  /** Why this computer cannot play any sound. */
  readonly playbackUnavailable?: string;
}

/** A generation-bound cancellation token shared by synthesis, cache, and playback. */
export class TtsSessionToken {
  readonly signal: AbortSignal;
  readonly generation: number;
  private readonly current: () => boolean;

  constructor(generation: number, signal: AbortSignal, current: () => boolean) {
    this.generation = generation;
    this.signal = signal;
    this.current = current;
  }

  isCurrent(): boolean { return !this.signal.aborted && this.current(); }
}

export type TtsRouterOptions = {
  cache?: TtsCache;
  audioPlayer?: AudioPlayer;
  cacheEnabled?: boolean;
  getEngineStatus?: (providerId: string) => TtsStatus | undefined;
  observeSynthesis?: (providerId: string) => ((outcome: TtsSynthesisOutcome) => void) | undefined;
  playbackUnavailable?: string;
};

export type TtsSynthesisOutcome = { ok: true } | { ok: false; error: unknown };

export type TtsProviderRegistration = {
  id: string;
  label: string;
  /** Stable model name shown in the Settings catalog. */
  modelName?: string;
  /** Where the synthesis engine runs. */
  hosting?: "local" | "cloud";
  /** Short value displayed in Settings; defaults to the registered label. */
  settingsLabel?: string;
  /** Always speaks its language while speech is on, whichever engine is selected for the others. */
  automatic?: boolean;
  provider: TtsProvider;
  /** Explicit host availability overrides the provider capability when supplied. */
  available?: boolean;
};

export type TtsProviderOption = {
  id: string;
  label: string;
  modelName?: string;
  hosting?: "local" | "cloud";
  settingsLabel?: string;
  available: boolean;
};

export class TtsRouter implements TtsProvider {
  private active: TtsProvider | null = null;
  private readonly registrations: readonly TtsProviderRegistration[];
  private readonly legacyRouting: boolean;
  // Preserve the configured selection so playback can explain a fallback to Disabled.
  private requestedId: string | undefined;
  private selectedId: string;
  private readonly nullId: string;
  private readonly cache: TtsCache;
  private readonly audioPlayer: AudioPlayer;
  private readonly cacheEnabled: boolean;
  private readonly getEngineStatus: TtsRouterOptions["getEngineStatus"];
  private readonly observeSynthesis: TtsRouterOptions["observeSynthesis"];
  readonly playbackUnavailable?: string;
  private generation = 0;
  private session: { token: TtsSessionToken; controller: AbortController } | null = null;

  constructor(registrations: readonly (TtsProviderRegistration | TtsProvider)[] = [], selectedProviderId?: string | TtsRouterOptions, options: TtsRouterOptions = {}) {
    const selectedId = typeof selectedProviderId === "string" ? selectedProviderId : undefined;
    const configuredOptions = typeof selectedProviderId === "object" ? selectedProviderId : options;
    const registered = registrations.every((item) => "id" in item && "provider" in item);
    this.registrations = registrations.map((item, index) => {
      if ("id" in item && "provider" in item) return item;
      return { id: `provider-${index}`, label: `Provider ${index + 1}`, provider: item };
    });
    this.legacyRouting = !registered;
    this.nullId = "null";
    this.getEngineStatus = configuredOptions.getEngineStatus;
    this.observeSynthesis = configuredOptions.observeSynthesis;
    this.playbackUnavailable = configuredOptions.playbackUnavailable;
    this.requestedId = selectedId;
    this.selectedId = this.resolveSelectedId(selectedId);
    this.cache = configuredOptions.cache ?? new TtsCache();
    this.audioPlayer = configuredOptions.audioPlayer ?? new WindowsWavAudioPlayer();
    this.cacheEnabled = configuredOptions.cacheEnabled ?? true;
  }

  private resolveSelectedId(id: string | undefined): string {
    const requested = id ? this.registrations.find((item) => item.id === id) : undefined;
    if (requested && this.availabilityFor(requested)) return requested.id;
    const disabled = this.registrations.find((item) => item.id === this.nullId);
    if (disabled && this.availabilityFor(disabled)) return disabled.id;
    if (this.getEngineStatus) return this.nullId;
    return this.registrations.find((item) => this.availabilityFor(item))?.id ?? this.nullId;
  }

  /** The engine that speaks a language: the one that always does, or the one with this ID. */
  private registrationFor(languageCode: string, id: string | undefined): TtsProviderRegistration | undefined {
    const automatic = this.requestedId === this.nullId ? undefined
      : this.registrations.find((item) => item.automatic && item.provider.supports(languageCode));
    return automatic ?? this.registrations.find((item) => item.id === id);
  }

  private availabilityFor(registration: TtsProviderRegistration): boolean {
    if (this.getEngineStatus) return true;
    return registration.available ?? registration.provider.isAvailable?.() ?? true;
  }

  get selectedProviderId(): string {
    const next = this.resolveSelectedId(this.selectedId);
    if (next !== this.selectedId) { this.stop(); this.selectedId = next; }
    return this.selectedId;
  }
  getProviderId(): string { return this.selectedProviderId; }
  getProviderOptions(): TtsProviderOption[] {
    return this.registrations.map((registration) => {
      const available = this.availabilityFor(registration);
      return {
        id: registration.id, label: registration.label,
        ...(registration.modelName === undefined ? {} : { modelName: registration.modelName }),
        ...(registration.hosting === undefined ? {} : { hosting: registration.hosting }),
        ...(registration.settingsLabel === undefined ? {} : { settingsLabel: registration.settingsLabel }),
        available,
      };
    });
  }
  options(): TtsProviderOption[] { return this.getProviderOptions(); }
  getProviderRegistrations(): readonly TtsProviderRegistration[] { return this.registrations; }

  setSelectedProviderId(id: string): string {
    const requested = this.registrations.find((item) => item.id === id);
    if (requested && !this.availabilityFor(requested)) return this.selectedProviderId;
    const next = this.resolveSelectedId(id);
    if (next !== this.selectedId) this.stop();
    this.requestedId = id;
    this.selectedId = next;
    return next;
  }
  selectProvider(id: string): string { return this.setSelectedProviderId(id); }

  configurationErrorForLanguage(languageCode: string): string | undefined {
    const registration = this.registrationFor(languageCode, this.requestedId);
    if (!registration?.provider.supports(languageCode)) return;
    if (!this.getEngineStatus) return registration.provider.getConfigurationError?.();
    const status = this.getEngineStatus(registration.id);
    if (status?.state === "not-configured") return [status.detail ?? status.summary, ...(status.hints ?? [])].join(" ");
  }

  supports(languageCode: string): boolean {
    if (this.legacyRouting) return this.registrations.some((registration) => this.availabilityFor(registration) && registration.provider.supports(languageCode));
    if (this.configurationErrorForLanguage(languageCode)) return true;
    const registration = this.registrationFor(languageCode, this.selectedProviderId);
    return Boolean(registration && this.availabilityFor(registration) && registration.provider.supports(languageCode));
  }

  async speak(request: TtsRequest): Promise<void> {
    if (!this.legacyRouting) {
      const configurationError = this.configurationErrorForLanguage(request.languageCode);
      if (configurationError) { this.stop(); throw new Error(configurationError); }
      if (this.playbackUnavailable) { this.stop(); throw new Error(this.playbackUnavailable); }
    }
    // Resolve readiness before creating the generation that will play audio.
    if (!this.legacyRouting) void this.selectedProviderId;
    const session = this.beginSession();
    const registration = this.legacyRouting
      ? this.registrations.find((candidate) => this.availabilityFor(candidate) && candidate.provider.supports(request.languageCode))
      : this.registrationFor(request.languageCode, this.selectedProviderId);
    if (!registration || !this.availabilityFor(registration)) { this.finishSession(session); throw new Error(`Selected TTS provider is unavailable.`); }
    const provider = registration.provider;
    if (!provider.supports(request.languageCode)) { this.finishSession(session); throw new Error(`No TTS provider supports language ${request.languageCode}.`); }
    const status = this.getEngineStatus?.(registration.id);
    if (status && status.state !== "ready") request.onStatus?.(`Engine ${status.summary}. Trying audio…`);
    this.active = provider;
    try {
      if (isTtsSynthesisProvider(provider)) await this.speakSynthesized(provider, registration.id, request, session.token);
      else await provider.speak(request, session.token);
    } catch (error) {
      if (session.token.signal.aborted || !session.token.isCurrent()) return;
      throw error;
    } finally {
      // Keep the provider selected so a subsequent request can stop an engine
      // that completed asynchronously or owns its own output queue.
    }
  }

  stop(): void {
    const session = this.session;
    this.session = null;
    session?.controller.abort();
    this.active?.stop();
    this.active = null;
    this.audioPlayer.stop();
  }

  private beginSession(): { token: TtsSessionToken; controller: AbortController } {
    this.stop();
    const controller = new AbortController();
    const generation = ++this.generation;
    let token!: TtsSessionToken;
    token = new TtsSessionToken(generation, controller.signal, () => this.session?.token === token);
    const session = { token, controller };
    this.session = session;
    return session;
  }

  private finishSession(session: { token: TtsSessionToken; controller: AbortController }): void {
    if (this.session === session) this.session = null;
  }

  private async speakSynthesized(provider: TtsSynthesisProvider, providerId: string, request: TtsRequest, token: TtsSessionToken): Promise<void> {
    const observe = this.observeSynthesis?.(providerId);
    const useCache = this.cacheEnabled && provider.cacheAudio !== false;
    const descriptor = descriptorForCache(provider.cacheDescriptor?.(request), "wav");
    const key: TtsCacheKey = { provider: providerId, voice: descriptor.voice, model: descriptor.model, languageCode: normalizeTtsLanguage(request.languageCode), text: request.text, format: descriptor.format };
    let audio: TtsAudio | null = null;
    if (useCache) {
      try { audio = await this.cache.get(key, token); } catch { audio = null; }
    }
    if (!token.isCurrent()) return;
    if (!audio) {
      try {
        audio = await provider.synthesize(request, token);
      } catch (error) {
        if (token.isCurrent()) observe?.({ ok: false, error });
        throw error;
      }
      if (!token.isCurrent()) return;
      observe?.({ ok: true });
      if (useCache) {
        try { await this.cache.set(key, audio, token); } catch { /* cache failures must not block playback */ }
      }
    }
    if (!token.isCurrent()) return;
    await this.audioPlayer.play(audio, token);
  }
}

/** Keeps the application usable before a real engine is selected. */
export class NullTtsProvider implements TtsProvider {
  supports(): boolean { return false; }
  async speak(): Promise<void> {}
  stop(): void {}
  isAvailable(): boolean { return true; }
}

/** Test adapter that records requests without producing sound. */
export class RecordingTtsProvider implements TtsProvider {
  readonly requests: TtsRequest[] = [];
  stopCount = 0;

  constructor(private readonly languageCodes: readonly string[]) {}

  supports(languageCode: string): boolean { return this.languageCodes.includes(languageCode); }
  async speak(request: TtsRequest): Promise<void> { this.requests.push(request); }
  stop(): void { this.stopCount += 1; }
}
