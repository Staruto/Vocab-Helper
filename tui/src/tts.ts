export type TtsRequest = {
  languageCode: string;
  text: string;
};

/** The seam implemented by every concrete text-to-speech engine. */
export interface TtsProvider {
  supports(languageCode: string): boolean;
  speak(request: TtsRequest): Promise<void>;
  stop(): void;
}

export class TtsRouter implements TtsProvider {
  private active: TtsProvider | null = null;

  constructor(private readonly providers: readonly TtsProvider[] = []) {}

  supports(languageCode: string): boolean {
    return this.providers.some((provider) => provider.supports(languageCode));
  }

  async speak(request: TtsRequest): Promise<void> {
    this.stop();
    const provider = this.providers.find((candidate) => candidate.supports(request.languageCode));
    if (!provider) throw new Error(`No TTS provider supports language ${request.languageCode}.`);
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
