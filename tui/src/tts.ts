import type { AudioPlayer } from "./audio-player.js";
import { WindowsWavAudioPlayer } from "./audio-player.js";
import { TtsCache, type TtsCacheKey, descriptorForCache, normalizeTtsLanguage } from "./tts-cache.js";
import { isTtsSynthesisProvider, type TtsAudio, type TtsSynthesisProvider } from "./tts-audio.js";

export type TtsRequest = {
  languageCode: string;
  text: string;
};

/** The seam implemented by every concrete text-to-speech engine. */
export interface TtsProvider {
  supports(languageCode: string): boolean;
  speak(request: TtsRequest, token?: TtsSessionToken): Promise<void>;
  stop(): void;
  /** Whether the host can run this provider. Providers may omit this when always available. */
  isAvailable?(): boolean;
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
};

export type TtsProviderRegistration = {
  id: string;
  label: string;
  /** Short value displayed in Settings; defaults to the registered label. */
  settingsLabel?: string;
  provider: TtsProvider;
  /** Explicit host availability overrides the provider capability when supplied. */
  available?: boolean;
  /** Whether the settings carousel should stop on this option while unavailable. */
  cycleWhenUnavailable?: boolean;
};

export type TtsProviderOption = {
  id: string;
  label: string;
  settingsLabel?: string;
  available: boolean;
  cycleWhenUnavailable?: boolean;
};

export class TtsRouter implements TtsProvider {
  private active: TtsProvider | null = null;
  private readonly registrations: readonly TtsProviderRegistration[];
  private readonly legacyRouting: boolean;
  private selectedId: string;
  private readonly nullId: string;
  private readonly cache: TtsCache;
  private readonly audioPlayer: AudioPlayer;
  private readonly cacheEnabled: boolean;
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
    this.nullId = this.registrations.find((item) => item.id === "null")?.id ?? this.registrations[0]?.id ?? "null";
    this.selectedId = this.resolveSelectedId(selectedId);
    this.cache = configuredOptions.cache ?? new TtsCache();
    this.audioPlayer = configuredOptions.audioPlayer ?? new WindowsWavAudioPlayer();
    this.cacheEnabled = configuredOptions.cacheEnabled ?? true;
  }

  private resolveSelectedId(id: string | undefined): string {
    if (id && this.registrations.some((item) => item.id === id)) return id;
    return this.registrations.some((item) => item.id === this.nullId) ? this.nullId : (this.registrations[0]?.id ?? this.nullId);
  }

  private selectedRegistration(): TtsProviderRegistration | undefined {
    return this.registrations.find((item) => item.id === this.selectedId);
  }

  private availabilityFor(registration: TtsProviderRegistration): boolean {
    return registration.available ?? registration.provider.isAvailable?.() ?? true;
  }

  get selectedProviderId(): string { return this.selectedId; }
  getProviderId(): string { return this.selectedId; }
  getProviderOptions(): TtsProviderOption[] {
    return this.registrations.map((registration) => ({
      id: registration.id, label: registration.label,
      ...(registration.settingsLabel === undefined ? {} : { settingsLabel: registration.settingsLabel }),
      ...(registration.cycleWhenUnavailable === undefined ? {} : { cycleWhenUnavailable: registration.cycleWhenUnavailable }),
      available: this.availabilityFor(registration),
    }));
  }
  options(): TtsProviderOption[] { return this.getProviderOptions(); }
  getProviderRegistrations(): readonly TtsProviderRegistration[] { return this.registrations; }

  setSelectedProviderId(id: string): string {
    const next = this.resolveSelectedId(id);
    if (next !== this.selectedId) this.stop();
    this.selectedId = next;
    return next;
  }
  selectProvider(id: string): string { return this.setSelectedProviderId(id); }

  supports(languageCode: string): boolean {
    if (this.legacyRouting) return this.registrations.some((registration) => this.availabilityFor(registration) && registration.provider.supports(languageCode));
    const registration = this.selectedRegistration();
    return Boolean(registration && this.availabilityFor(registration) && registration.provider.supports(languageCode));
  }

  async speak(request: TtsRequest): Promise<void> {
    const session = this.beginSession();
    const registration = this.legacyRouting
      ? this.registrations.find((candidate) => this.availabilityFor(candidate) && candidate.provider.supports(request.languageCode))
      : this.selectedRegistration();
    if (!registration || !this.availabilityFor(registration)) { this.finishSession(session); throw new Error(`Selected TTS provider is unavailable.`); }
    const provider = registration.provider;
    if (!provider.supports(request.languageCode)) { this.finishSession(session); throw new Error(`No TTS provider supports language ${request.languageCode}.`); }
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
    const descriptor = descriptorForCache(provider.cacheDescriptor?.(request), "wav");
    const key: TtsCacheKey = { provider: providerId, voice: descriptor.voice, model: descriptor.model, languageCode: normalizeTtsLanguage(request.languageCode), text: request.text, format: descriptor.format };
    let audio: TtsAudio | null = null;
    if (this.cacheEnabled) {
      try { audio = await this.cache.get(key, token); } catch { audio = null; }
    }
    if (!token.isCurrent()) return;
    if (!audio) {
      audio = await provider.synthesize(request, token);
      if (!token.isCurrent()) return;
      if (this.cacheEnabled) {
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
