import type { TtsProvider, TtsRequest } from "../../src/tts/tts.js";

/** Records requests without producing sound. */
export class RecordingTtsProvider implements TtsProvider {
  readonly requests: TtsRequest[] = [];
  stopCount = 0;

  constructor(private readonly languageCodes: readonly string[]) {}

  supports(languageCode: string): boolean { return this.languageCodes.includes(languageCode); }
  async speak(request: TtsRequest): Promise<void> { this.requests.push(request); }
  stop(): void { this.stopCount += 1; }
}
