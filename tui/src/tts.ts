export type TtsRequest = {
  languageCode: string;
  text: string;
};

/** The seam implemented by every concrete text-to-speech engine. */
export interface TtsProvider {
  supports(languageCode: string): boolean;
  speak(request: TtsRequest): Promise<void>;
  stop(): void;
  /** Whether the host can run this provider. Providers may omit this when always available. */
  isAvailable?(): boolean;
}

export type TtsProviderRegistration = {
  id: string;
  label: string;
  /** Short value displayed in Settings; defaults to the registered label. */
  settingsLabel?: string;
  provider: TtsProvider;
  /** Explicit host availability overrides the provider capability when supplied. */
  available?: boolean;
};

export type TtsProviderOption = {
  id: string;
  label: string;
  settingsLabel?: string;
  available: boolean;
};

export class TtsRouter implements TtsProvider {
  private active: TtsProvider | null = null;
  private readonly registrations: readonly TtsProviderRegistration[];
  private readonly legacyRouting: boolean;
  private selectedId: string;
  private readonly nullId: string;

  constructor(registrations: readonly (TtsProviderRegistration | TtsProvider)[] = [], selectedProviderId?: string) {
    const registered = registrations.every((item) => "id" in item && "provider" in item);
    this.registrations = registrations.map((item, index) => {
      if ("id" in item && "provider" in item) return item;
      return { id: `provider-${index}`, label: `Provider ${index + 1}`, provider: item };
    });
    this.legacyRouting = !registered;
    this.nullId = this.registrations.find((item) => item.id === "null")?.id ?? this.registrations[0]?.id ?? "null";
    this.selectedId = this.resolveSelectedId(selectedProviderId);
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
    this.stop();
    const registration = this.legacyRouting
      ? this.registrations.find((candidate) => this.availabilityFor(candidate) && candidate.provider.supports(request.languageCode))
      : this.selectedRegistration();
    if (!registration || !this.availabilityFor(registration)) throw new Error(`Selected TTS provider is unavailable.`);
    const provider = registration.provider;
    if (!provider.supports(request.languageCode)) throw new Error(`No TTS provider supports language ${request.languageCode}.`);
    this.active = provider;
    try {
      await provider.speak(request);
    } finally {
      // Keep the provider selected so a subsequent request can stop an engine
      // that completed asynchronously or owns its own output queue.
    }
  }

  stop(): void {
    this.active?.stop();
    this.active = null;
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
